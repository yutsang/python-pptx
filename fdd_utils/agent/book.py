"""A whole databook written by the agent: open the workbook, write every account in scope, write each statement's overview, export one deck.

The app, the command line (fdd_agent.py book) and the trials (ad-hoc/workbench/entity_trial.py) share this path; it adds nothing the
working session (workspace.py) does not already do, in the order the trials measured: Python decides the accounts in scope (the
reconciliation selection), each account is written from its own evidence by WorkSession.draft_entity (the controller reads the evidence,
the model writes once, the verifier checks, a rejected sentence is repaired alone), the executive summary of each statement is written
from the finished paragraphs, and one deck is exported from the accepted paragraphs and the drafts the verifier did not accept (their
rejected sentences marked red or orange, the account named in the delivery decision, which blocks). No text from an earlier run fills an
account the agent did not finish.

Cost control. A model call is paid for. The runaway guards of one book are agent.max_calls_per_account (default 40) and
agent.max_tokens_per_account (default 120000) times the accounts, not agent.max_model_calls and agent.max_session_tokens, which belong to one
ask or edit session; none of them is a quota (a cap that stops a model midway costs the run again). The caps on seconds, cost and
escalations in the agent block apply as they do everywhere.
"""
from __future__ import annotations

import hashlib
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

REPO_ROOT = Path(__file__).resolve().parents[2]
#: where an account that ends with a refused sentence is kept as one case (issues.py); git-ignored with the rest of fdd_utils/output
ISSUE_DIR = REPO_ROOT / "fdd_utils" / "output" / "agent_issues"
_CHINESE = ("Chi", "Chn", "chinese", "Chinese")


def code_fingerprint() -> Dict[str, Any]:
    """sha256 of the code a run depends on, line endings normalised: the company folder is not a git checkout, so this is how a run says
    which frozen version it used."""
    files = sorted(list((REPO_ROOT / "fdd_utils" / "agent").glob("*.py"))
                   + list((REPO_ROOT / "fdd_utils" / "agent" / "playbooks").glob("*.playbook"))     # what a person wrote for reading a kind of tab (agent.harness)
                   + [REPO_ROOT / "fdd_utils" / "ai" / n for n in ("claims.py", "evidence_contract.py", "validator.py", "source_index.py")]
                   + [REPO_ROOT / "fdd_utils" / "workbook" / n for n in ("supporting.py", "inspector.py", "statements.py", "schedules.py")]
                   + [REPO_ROOT / "fdd_utils" / "financial_common.py", REPO_ROOT / "fdd_utils" / "report_lengths.yml"])
    total = hashlib.sha256()
    count = 0
    for f in files:
        if not f.exists():
            continue
        count += 1
        total.update(f.relative_to(REPO_ROOT).as_posix().encode())
        total.update(f.read_bytes().replace(b"\r\n", b"\n"))
    return {"sha256": total.hexdigest(), "short": total.hexdigest()[:12], "files": count}


def book_cap(config: Optional[Dict[str, Any]], accounts: int) -> Optional[int]:
    """The runaway guard on model calls for a book of this many accounts (the overviews and a review pass count as two more), or None."""
    from .flag import max_calls_per_account
    per = max_calls_per_account(config)
    return per * (accounts + 2) if per else None


def book_token_cap(config: Optional[Dict[str, Any]], accounts: int) -> Optional[int]:
    """The runaway guard on charged tokens for a book of this many accounts (two more for the overviews and a review), or None."""
    from .flag import max_tokens_per_account
    per = max_tokens_per_account(config)
    return per * (accounts + 2) if per else None


def open_book(workbook: str, *, entity: str = "", sheet: Optional[str] = None, financials_from: Optional[str] = None,
              financials_sheet: Optional[str] = None, mapping_overrides: Optional[Dict[str, str]] = None,
              layout_overrides: Optional[Dict[str, Dict[str, str]]] = None, model_type: str = "",
              model_name: Optional[str] = None, language: str = "", config: Optional[Dict[str, Any]] = None, model: Any = None,
              escalation: Any = None, limits: Any = None, policy: Any = None, budget: Any = None, thinking: str = "", session_path: Optional[str] = None,
              extraction: Optional[Dict[str, Any]] = None) -> Any:
    """A WorkSession over the workbook, writing with the model the caller names (the app's dropdown, --model) unless agent.models in
    config.yml names one, then that wins. `model` is a callable (a scripted writer) used instead of any provider."""
    from . import flag as F
    from .workspace import WorkSession
    if config is None:
        config = F._config(None)
    kwargs: Dict[str, Any] = {"budget": budget or F.agent_budget(config), "limits": limits or F.agent_limits(config),
                              "policy": policy or F.agent_policy(config), "config": config, "prepare": None,
                              "thinking": thinking}
    if model is not None:
        kwargs.update(model=model, escalation=escalation, model_name=model_name or "injected")
    else:
        configured = bool(F.role_config(config, "primary").get("provider"))
        kwargs.update(model_type="" if configured else model_type, model_name=None if configured else model_name)
    work = WorkSession.open(workbook, session_path=session_path, entity=entity or "", sheet=None if financials_from else sheet, financials_from=financials_from,
                            financials_sheet=financials_sheet if financials_from else None,
                            mapping_overrides=dict(mapping_overrides or {}) or None, layout_overrides=layout_overrides or None,
                            extraction=extraction, **kwargs)
    if language:
        work.source.language = "Chi" if str(language).strip() in _CHINESE else "Eng"
    return work


@dataclass
class BookResult:
    work: Any
    accounts: List[str]
    rows: List[Dict[str, Any]] = field(default_factory=list)
    stopped: str = ""
    overview: Dict[str, str] = field(default_factory=dict)
    overview_error: str = ""
    editorial: Dict[str, Any] = field(default_factory=dict)       # agent.harness "editor": {section: its notes, what was dropped}
    editorial_error: str = ""
    export: Optional[Dict[str, Any]] = None
    ai_results: Dict[str, Any] = field(default_factory=dict)
    issue_cases: int = 0
    seconds: float = 0.0
    survey: Any = None                  # graph.Survey when agent.survey is on: what the supervising model looked at, before the paragraphs were written
    survey_error: str = ""
    layout_pass: Dict[str, Any] = field(default_factory=dict)     # agent.autoapply_wide: {account: what the reading before its paragraph did}

    @property
    def deck(self) -> Dict[str, Any]:
        """The export record (path, delivery, layout) when a deck was written, even a draft one the delivery decision blocks."""
        return (self.export or {}).get("data") or {}

    @property
    def deck_path(self) -> str:
        return str(self.deck.get("path") or "")

    @property
    def delivery(self) -> Dict[str, Any]:
        return self.deck.get("delivery") or {}

    @property
    def error(self) -> Dict[str, Any]:
        return (self.export or {}).get("error") or {}

    @property
    def finished(self) -> List[str]:
        return [a for a, c in self.work.source.candidates.items() if c.accepted and c.validated and not str(a).startswith("__")]

    def books(self) -> Dict[str, Any]:
        return self.work.shared.summary()

    @property
    def first_error(self) -> str:
        """The first thing that went wrong with a model or an account, in the words it was reported in ('' when nothing did): a provider
        that is not configured, a refused key, a timeout. Without it a run in which no account could be written says only that."""
        for row in self.rows:
            if row.get("error"):
                return str(row["error"])[:300]
        for turn in getattr(self.work, "turns", []):
            report = getattr(turn, "report", None) or {}
            for key in ("model_error", "error"):
                if report.get(key):
                    return str(report[key])[:300]
        return ""

    @property
    def why_no_text(self) -> str:
        """Why no account has a paragraph, in words: the first real error if there was one, else how the accounts ended (a model that
        answered but whose sentences the verifier would not carry is not a model that is unreachable)."""
        if self.first_error:
            return self.first_error
        stops: Dict[str, int] = {}
        for row in self.rows:
            stops[str(row.get("stop_reason") or "?")] = stops.get(str(row.get("stop_reason") or "?"), 0) + 1
        if not stops:
            return ""
        ended = ", ".join(f"{k}: {n}" for k, n in sorted(stops.items(), key=lambda kv: -kv[1])[:3])
        return (f"the model answered, but none of the {len(self.accounts)} accounts produced a paragraph with a sentence the verifier "
                f"would carry ({ended}); try another model, or read what the writer was shown with inspect_evidence.py")

    @property
    def marked(self) -> List[str]:
        """Drafts carried into the deck with the sentences the verifier refused marked (red or orange)."""
        from . import tools as T
        return T.drafts_to_mark(self.work.source)

    def summary_lines(self, name: str = "") -> List[str]:
        """What a run did, in a screenful: accounts finished, marked and not drafted, the deck and what blocks it, the books."""
        books = self.books()
        finished, marked = self.finished, self.marked
        lines = [f"BOOK  {name}  source version {self.work.source.source_version}",
                 f"accounts in scope {len(self.accounts)}   finished {len(finished)}   drafts carried with marked sentences {len(marked)}   "
                 f"not drafted {len([a for a in self.accounts if a not in finished and a not in marked])}"]
        if self.stopped:
            lines.append(f"STOPPED: {self.stopped}")
        if not finished and not self.marked and self.why_no_text:
            lines.append(f"NO ACCOUNT WAS WRITTEN. {self.why_no_text}")
        if self.overview:
            lines.append("executive summary written for: " + ", ".join(sorted(self.overview)))
        elif self.overview_error:
            lines.append(f"executive summary NOT written: {self.overview_error}")
        if self.export is not None:
            if self.deck_path:
                lines.append(f"deck: {self.deck_path}   delivery: {self.delivery.get('status')}")
                # the ones that decide the status, the blocking first: taken before any cut, because a book with eighteen informational findings
                # ahead of its review ones showed a deck that needs review and not one word of why (2026-11-20, first real run of a whole book)
                gating = sorted((f for f in (self.delivery.get("findings") or []) if f.get("severity") in ("blocked", "review")),
                                key=lambda f: 0 if f.get("severity") == "blocked" else 1)
                for finding in gating[:8]:
                    lines.append(f"  [{finding['severity']}] {finding.get('account') or 'deck'}: {str(finding.get('message'))[:160]}")
                if len(gating) > 8:
                    lines.append(f"  ... and {len(gating) - 8} more that decide it")
            else:
                lines.append(f"NO DECK: [{self.error.get('code')}] {str(self.error.get('message'))[:200]}")
        lines.append(f"model calls {books['calls']}   charged tokens {books['charged_tokens']:,}"
                     + (f"   cost {books['cost']:.2f} yuan" if books.get("cost") is not None else "") + f"   {self.seconds}s")
        for role, row in (books.get("by_role") or {}).items():
            named = f", the provider names it {', '.join(row['models_reported'])}" if row.get("models_reported") else ""
            reasoning = f" (reasoning {row['reasoning']:,})" if row.get("reasoning") else ""
            lines.append(f"  {role}: {row.get('model') or '?'} on {row.get('provider') or '?'}{named}   calls {row['calls']} (failed {row['failed']})   "
                         f"tokens in {row['prompt_provider']:,} out {row['completion_provider']:,}{reasoning}")
        unfinished = [a for a in self.accounts if a not in finished]
        if unfinished:
            by_account = {r.get("account"): r for r in self.rows}
            for account in unfinished[:12]:
                row = by_account.get(account) or {}
                lines.append(f"  {account}: " + ("a draft carried with marked sentences" if account in marked
                                                  else f"not drafted ({row.get('stop_reason') or 'not reached'}" + (f": {str(row['error'])[:100]}" if row.get("error") else "") + ")"))
            if len(unfinished) > 12:
                lines.append(f"  ... and {len(unfinished) - 12} more")
        if self.issue_cases:
            lines.append(f"{self.issue_cases} account(s) with a refused sentence kept as cases (free to re-check: python ad-hoc/workbench/issue_cases.py replay)")
        return lines


def preflight(work: Any, accounts: List[str], *, max_calls: Optional[int] = None, max_tokens: Optional[int] = None,
              ping: bool = False) -> Tuple[List[str], bool]:
    """What a run of these accounts would use, said before it spends anything: the accounts, the model that would write (the one the
    session builds, so a provider that is not configured is found here), the ceilings, and what the ceilings allow at the model's price.
    With `ping`, one tiny call to that model (a few tokens) to see that the key and the gateway answer and which model it names.
    Returns (lines, ok)."""
    lines = [f"PREFLIGHT  {len(accounts)} account(s) in scope: " + ", ".join(accounts[:40]) + (" ..." if len(accounts) > 40 else "")]
    try:
        primary = work._router().roles["primary"]
    except Exception as exc:                                                    # noqa: BLE001
        return lines + [f"PROBLEM the model cannot be built: {type(exc).__name__}: {str(exc)[:300]}"], False
    lines.append(f"model  {primary.model or '?'} on {primary.provider or '?'}"
                 + (f"   (asked for {primary.provider_requested}, not configured: the client fell back)" if primary.provider_requested else ""))
    if primary.price:
        lines.append(f"price  {primary.price[0]:g} in / {primary.price[1]:g} out yuan per million tokens (config.yml)")
    else:
        lines.append("price  none written in config.yml for this model, so no cost can be shown")
    calls = max_calls if max_calls is not None else book_cap(work.config, len(accounts))
    tokens = max_tokens if max_tokens is not None else book_token_cap(work.config, len(accounts))
    lines.append(f"guards  model calls <= {calls if calls else 'no cap'}   charged tokens <= {format(tokens, ',') if tokens else 'no cap'}")
    if tokens and primary.price:
        lines.append(f"worst case  every account using its whole allowance: {tokens:,} tokens, at most {tokens * max(primary.price) / 1e6:.2f} yuan "
                     f"(a run that goes well uses far less; the run's own last lines give the real figure)")
    ok = True
    if ping:
        started = time.perf_counter()
        try:
            reply = primary.call("Answer with the single word OK.", "OK?", 64) or {}
        except Exception as exc:                                                # noqa: BLE001
            return lines + [f"PING FAILED  {type(exc).__name__}: {str(exc)[:300]}"], False
        said = str(reply.get("content") or "").strip()
        lines.append(f"ping  answered in {time.perf_counter() - started:.1f}s with {said[:30]!r}   tokens {reply.get('prompt_tokens')} in, "
                     f"{reply.get('completion_tokens')} out   the provider names the model: {reply.get('model_reported') or 'not stated'}")
        if not said:
            lines.append("PROBLEM the reply is empty: the key and the gateway answered, but no text came back")
            ok = False
    lines.append("nothing was written" if ok else "stopped before writing anything")
    return lines, ok


def run_pages(work: Any, *, on_account: Optional[Callable[..., Any]] = None, max_calls: Optional[int] = None,
              max_tokens: Optional[int] = None) -> List[str]:
    """The QoE and NAV pages' commentary alone (fdd_agent.py book --pages-only): the accounts the pages add and nothing else, no statement account, no overview, no
    deck. Returns the accounts it asked about ([] when either switch is off or no table was found). The ceilings are the book's, for that many accounts."""
    from . import nav_qoe
    keys = nav_qoe.prepare(work)
    if not keys:
        return []
    cap = max_calls if max_calls is not None else book_cap(work.config, len(keys))
    if cap is not None:
        work.max_model_calls = cap
    work.shared.limits.max_tokens = max_tokens if max_tokens is not None else book_token_cap(work.config, len(keys))
    nav_qoe.write(work, on_account=on_account)
    return keys


def results_for_deck(work: Any) -> Dict[str, Any]:
    """The per-account results as the deck and the app's commentary tabs read them (claims.to_legacy_result): the accepted drafts and
    the drafts carried with their rejected sentences marked."""
    from .export import merged_results
    return merged_results(work.source, work.first_generation_accounts(), first_generation=True)


def request_for(account: str, guidance: str = "") -> str:
    """What an account is asked: its paragraph, from the evidence, and a person's remarks on it when there are some."""
    text = f"根据工作簿中的证据，撰写{account}的报告段落"
    guidance = str(guidance or "").strip()
    return f"{text}。使用者对这个科目的补充要求（只在证据支持时采纳）：{guidance}" if guidance else text


def _log_phases(work: Any, result: Any, phases: Dict[str, float]) -> None:
    """With agent.harness on: where the minutes of a whole-book run went (the phases, and the model calls by what they were for), as one line of the harness log
    that harness_report.py prints. 2026-12-09, the second real run: 'generating the deck takes very long' and nothing to say which part."""
    from . import harness as H
    if not H.parts_of(work.source):
        return
    try:
        by: Dict[str, List[float]] = {}
        for r in getattr(work.shared, "records", []) or []:
            row = by.setdefault(str(getattr(r, "purpose", "") or "write"), [0, 0.0, 0.0, 0])
            row[0] += 1
            row[1] += float(getattr(r, "seconds", 0) or 0)
            row[2] = max(row[2], float(getattr(r, "seconds", 0) or 0))
            row[3] += int(getattr(r, "charged", 0) or 0)
        text = "; ".join(f"{k} {int(v[0])} calls {v[1]:.0f}s (slowest {v[2]:.0f}s) {v[3]:,} tokens" for k, v in sorted(by.items(), key=lambda kv: -kv[1][1]))
        H.log_event(work.source, "book", by="book", ok=not result.stopped, seconds=result.seconds, accounts=len(result.accounts),
                    survey_s=round(phases.get("survey", 0.0), 1), accounts_s=round(phases.get("accounts", 0.0), 1), overview_s=round(phases.get("overview", 0.0), 1),
                    deck_s=round(phases.get("deck", 0.0), 1), text=text)
    except Exception:                                                        # noqa: BLE001 -- a log line is no reason to lose a book
        pass


def run_book(work: Any, accounts: Optional[List[str]] = None, *, on_account: Optional[Callable[..., Any]] = None,
             on_review: Optional[Callable[..., Any]] = None, overview: bool = True, deck: bool = True, out_path: str = "",
             issues_dir: Optional[Any] = ISSUE_DIR, max_calls: Optional[int] = None, max_tokens: Optional[int] = None,
             guidance: Optional[Dict[str, str]] = None, on_survey: Optional[Callable[[Dict[str, str]], None]] = None) -> BookResult:
    """Write every account in scope (or `accounts`), the overviews, and export the deck. `on_account(key, turn)` is called as each
    account finishes; `guidance` is a person's remarks per account (the app's "User remarks"), put to the writer with that account's
    request. Returns what was written; a model that failed or a budget that ran out is in the result, not raised."""
    from . import routing as R
    started = time.perf_counter()
    keys = list(accounts or work.entity_accounts())
    # the QoE and NAV pages (agent.nav_qoe and the tick box): their contracts, so the ceilings count the accounts they add; [] and nothing read when either is off
    from . import nav_qoe
    bridge_keys = nav_qoe.prepare(work, guidance)
    cap = max_calls if max_calls is not None else book_cap(work.config, len(keys) + len(bridge_keys))
    if cap is not None:
        work.max_model_calls = cap
    tokens = max_tokens if max_tokens is not None else book_token_cap(work.config, len(keys) + len(bridge_keys))
    work.shared.limits.max_tokens = tokens          # a book's guard replaces the session cap of an ask or edit (None: no cap)
    result = BookResult(work=work, accounts=keys)
    phases: Dict[str, float] = {}
    from . import harness as H
    H.log_event(work.source, "run_start", accounts=len(keys))          # harness_report.py reads from the last of these (a log keeps every run)
    from . import flag as F
    if F.survey(work.config) or F.explore(work.config):
        from . import graph as G
        phase = time.perf_counter()
        try:
            # with agent.explore the survey works on the session's one state with the new tools; its steps go to on_survey as they happen
            work.survey = result.survey = G.supervise(work.source, work._router(), role=F.survey_role(work.config), max_steps=F.survey_steps(work.config),
                                                      explore=F.explore(work.config), on_step=on_survey)
        except R.BudgetExhausted as exc:
            result.survey_error = str(exc)
        except Exception as exc:                                            # noqa: BLE001 -- the survey is an addition: the paragraphs are written without it
            result.survey_error = f"{type(exc).__name__}: {exc}"
        phases["survey"] = time.perf_counter() - phase
    if F.autoapply_wide(work.config):
        from . import layout_pass as LP
        phase = time.perf_counter()
        result.layout_pass = LP.run(work, keys)                              # before the first paragraph: the labels the writer reads are the better ones
        phases["layout"] = time.perf_counter() - phase
    work.deck["whole_book"] = {"at": time.strftime("%Y-%m-%dT%H:%M:%S"), "accounts": len(keys)}     # the session's drafts are now the deck
    remarks = {k: request_for(k, v) for k, v in (guidance or {}).items() if str(v or "").strip()}
    phase = time.perf_counter()
    done = work.draft_entity(keys, on_account=on_account, on_review=on_review, instructions=remarks or None)
    phases["accounts"] = time.perf_counter() - phase
    result.rows = done["rows"]
    result.stopped = next((r.get("error") or "the model-call budget of this run was reached" for r in done["rows"]
                           if r.get("stop_reason") == "budget_session"), "")
    if bridge_keys and not result.stopped:
        # no on_account: the page's progress counts the accounts it was told about, and these are not among them
        phase = time.perf_counter()
        written = nav_qoe.write(work, guidance)
        work.deck["bridges"] = {r["account"]: {"ok": r.get("ok"), "stop_reason": r.get("stop_reason")} for r in written.get("rows", []) if r.get("account")}
        phases["bridges"] = time.perf_counter() - phase
    elif bridge_keys:
        # the pages were never asked about: the run stopped first. Said on the page's finding, so the blank commentary has its reason
        nav_qoe.session_of(work).bridge_stops = {key: f"the run stopped before the pages were written: {result.stopped}"[:120] for key in bridge_keys}
    phase = time.perf_counter()
    if overview and not result.stopped:
        try:
            written = work.write_overview("escalation", keys)
            result.overview = {s: e["text"] for s, e in written.items() if e.get("text")}
        except R.BudgetExhausted as exc:
            result.overview_error = str(exc)
    phases["overview"] = time.perf_counter() - phase
    if H.on(work.source, "editor") and not result.stopped:
        phase = time.perf_counter()
        try:
            result.editorial = work.editorial_review("escalation", keys)
        except R.BudgetExhausted as exc:
            result.editorial_error = str(exc)
        except Exception as exc:                                            # noqa: BLE001 -- the editor is an addition: the deck is made without it
            result.editorial_error = f"{type(exc).__name__}: {exc}"
        phases["editor"] = time.perf_counter() - phase
    phase = time.perf_counter()
    if deck:
        result.export = work.export(out_path=out_path, first_generation=True)
    phases["deck"] = time.perf_counter() - phase
    result.ai_results = results_for_deck(work) if work.first_generation_accounts() else {}
    if issues_dir is not None:
        from . import issues
        try:
            result.issue_cases = len(issues.capture(work.source, issues_dir, entity=Path(work.source.workbook_path).stem,
                                                    code=code_fingerprint()["short"]))
        except OSError:
            result.issue_cases = 0
    result.seconds = round(time.perf_counter() - started, 1)
    _log_phases(work, result, phases)
    return result


def redraft(work: Any, account: str, guidance: str = "") -> Dict[str, Any]:
    """Write one account again, with the person's guidance as the request (the app's per-account box). Returns the account's result as
    the commentary tabs read it, or {} when the model did not finish it (the earlier draft stands)."""
    from ..ai import claims as cl
    key = work.source.resolve_account(account) or account
    work.draft_entity([key], instructions={key: request_for(key, guidance)})
    candidate = work.source.candidates.get(key)
    if candidate is None or not candidate.claims:
        return {}
    from . import harness as H
    return cl.to_legacy_result(key, candidate.claims, candidate.outcome, flags=candidate.flags, grade=H.on(work.source, "grade"))
