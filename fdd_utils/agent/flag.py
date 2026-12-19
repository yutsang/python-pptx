"""What the agent block of config.yml says, read from one place: the budgets of a run, the call caps, the routing, and the flags the
controller reads (prepared write, repair of an inference, the read of a sentence's binding, ...). The agent is the app's one path: there
is no switch."""
from __future__ import annotations

import os
from typing import Any, Dict, Optional

from .controller import Budget


def _config(config: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    if config is not None:
        return config
    try:
        from ..ai import FDDConfig
        return FDDConfig().config or {}
    except Exception:
        return {}


def profile_open(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.profile: open (default: not set). The app's agent runs on a model that costs next to nothing (Flash), and the owner wants it to find
    its own answers (2026-12-12): with this profile every limit below that is a number is wider unless the config names it. A value written in
    the config (0 for no cap included) always wins. Nothing but these numbers changes: the verifier, the budgets' meaning and every prompt are the
    same, and off, the defaults are what they were."""
    return str(((_config(config).get("agent") or {}).get("profile")) or "").strip().lower() == "open"


def _wide(config: Optional[Dict[str, Any]], key: str, normal: Any, opened: Any, kind: Any = int) -> Any:
    """The config's own value for `key`, else the wider default under the open profile, else the normal one."""
    value = (_config(config).get("agent") or {}).get(key)
    if value not in (None, "") and not (profile_open(config) and kind(value) == kind(normal)):
        return kind(value)                  # a number the machine chose; the shipped default written out in config.yml is not a choice, so `open` still widens it
    return opened if profile_open(config) else normal


def agent_budget(config: Optional[Dict[str, Any]] = None) -> Budget:
    defaults = Budget()
    return Budget(
        max_steps=_wide(config, "max_steps", defaults.max_steps, 24), max_seconds=_wide(config, "max_seconds", defaults.max_seconds, 900.0, float),
        max_tokens=_wide(config, "max_tokens", defaults.max_tokens, 400_000), max_no_progress=_wide(config, "max_no_progress", defaults.max_no_progress, 4),
        max_rejections=_wide(config, "max_rejections", defaults.max_rejections, 4))


def max_calls_per_account(config: Optional[Dict[str, Any]] = None) -> Optional[int]:
    """agent.max_calls_per_account (default 40, 0 = no cap): the runaway guard of a whole book is this times its accounts (book.py). It is
    far above what an account needs (a write, a repair or two, a read of a sentence's binding); it is there for a loop that does not end."""
    value = (_config(config).get("agent") or {}).get("max_calls_per_account")
    if value in (None, "") or (profile_open(config) and int(value) == 40):
        return 120 if profile_open(config) else 40
    return int(value) or None


def max_tokens_per_account(config: Optional[Dict[str, Any]] = None) -> Optional[int]:
    """agent.max_tokens_per_account (default 120000, 0 = no cap): the runaway guard on the tokens a whole book may charge is this times its
    accounts (book.py). A normal account charges a small fraction of it. agent.max_session_tokens is for one ask or edit session and is not
    applied to a book: a cap that stops a model half way costs the run again."""
    value = (_config(config).get("agent") or {}).get("max_tokens_per_account")
    if value in (None, "") or (profile_open(config) and int(value) == 120_000):
        return 400_000 if profile_open(config) else 120_000
    return int(value) or None


def agent_max_model_calls(config: Optional[Dict[str, Any]] = None) -> Optional[int]:
    """A hard cap on model calls over one working session (agent.max_model_calls); None means no cap."""
    value = (_config(config).get("agent") or {}).get("max_model_calls")
    return int(value) if value not in (None, "", 0) else None


# ---------------------------------------------------------------------------------------------------------------------------
# Routing and the shared budget (routing.py). Everything below is read from the agent block; nothing here switches a default.
# ---------------------------------------------------------------------------------------------------------------------------

def _agent_block(config: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    return _config(config).get("agent") or {}


def _on_unless_off(config: Optional[Dict[str, Any]], key: str) -> bool:
    """A switch that is on unless the config says no (2026-12-16, the owner: what the company runs is the code's default, the config is not where it is set). A key that is
    absent or empty is on; `false` is the one way to turn it off."""
    value = _agent_block(config).get(key)
    return True if value in (None, "") else bool(value)


def prepared_write(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.prepared_write (default true): a paragraph for one known account is written once from evidence the controller read
    itself, then repaired claim by claim; false sends it through the tool loop from the first step, as before."""
    value = _agent_block(config).get("prepared_write")
    return True if value is None else bool(value)


def lead_write(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.lead_write (default false): the model leads each paragraph -- it reads the evidence and records what must be said,
    decides who writes, checks every claim against what it cites and the verifier's report, and decides. Python reads the workbook,
    computes, and verifies as a tool. With agent.models.escalation set, that model leads and the primary writes."""
    return bool(_agent_block(config).get("lead_write"))


def findings_role(config: Optional[Dict[str, Any]] = None) -> str:
    """agent.findings_role (default escalation, else the primary): the model that reads the whole book and writes the key findings (step 4 of the page)."""
    return str(_agent_block(config).get("findings_role") or "escalation")


def findings_steps(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.findings_steps (default 24, at most 64): the most replies the agent takes in step 4 (each is one model call and carries up to eight steps)."""
    try:
        return max(2, min(int(_agent_block(config).get("findings_steps") or (64 if profile_open(config) else 24)), 64))
    except (TypeError, ValueError):
        return 24


def buyside(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.buyside (default true since 2026-12-16, false turns it off): the writer is the buyer's adviser and not a transcriber. It may add, after the facts, what a buyer would
    take from them (what it means for the net assets or the price, a debt or debt-like item, the quality of a balance, a concentration, a
    related-party dependence, what to confirm with management), and offer a cause the notes do not state as a possibility, marked as an
    inference (the deck colours it for a person) and followed by what to ask; and it is shown the team's own sentences for the account
    (mappings.yml patterns) as the form to follow, with every fact still from the evidence. Off, the writer states figures, notes and
    nothing else, which read as mechanical."""
    return _on_unless_off(config, "buyside")


def survey(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.survey (default true since 2026-12-16, false turns it off): before the paragraphs are written a model supervises a survey that starts from the Financials lines
    (graph.supervise): it reads the state of every line (its tab, what the tab holds, what is missing) and chooses, step by step, what to
    search for or read in the workbook; what a search finds on a line with a tab is filed as notes the writer may cite. At most
    agent.survey_steps replies (default 32, at most 64), by agent.survey_role (default escalation, else the primary)."""
    return _on_unless_off(config, "survey")


def survey_steps(config: Optional[Dict[str, Any]] = None) -> int:
    try:
        return max(1, min(int(_agent_block(config).get("survey_steps") or (64 if profile_open(config) else 32)), 64))
    except (TypeError, ValueError):
        return 32


def survey_role(config: Optional[Dict[str, Any]] = None) -> str:
    return str(_agent_block(config).get("survey_role") or "escalation")


def explore(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.explore (default false): the agent works on the one state of the databook with its own hands on the workbook (PLAN_agent_state.md):
    the survey and the key findings may map, grep (words or numbers), read stages and ranges with no ten-column limit, and bind a range to a
    Financials line; a support it binds is read by Python into facts the writer may cite (state.py, explore.py); the writer is shown the line's
    state; the state is saved with the working session. Off, everything is as it was before (the baseline is identical). Off until the books
    of PLAN_agent_state.md's acceptance list have been run with it. agent.harness (below) turns it on as well: its notes live on this state."""
    return bool(_agent_block(config).get("explore")) or bool(harness_parts(config))


#: the parts of the harness (harness.py, PLAN_harness.md); agent.harness_off names the ones to leave out
HARNESS_PARTS = ("notes", "playbooks", "recall", "compact", "hands", "wrap", "triage", "explain", "focus", "grade", "autoapply", "leads", "editor")


def harness_parts(config: Optional[Dict[str, Any]] = None) -> frozenset:
    """agent.harness (default true since 2026-12-16, false turns it off): the working habits of an agent harness, after Hermes Agent and offline (PLAN_harness.md). The book's
    working notes (bounded, a lead and never a fact), playbooks for reading a kind of tab, recall over the session's own earlier work, a
    summary of the older turns of a long chat, and the survey's read-only hands in the chat. It makes agent.explore true. Off, nothing
    changes (the baseline is identical). agent.harness_off lists parts to leave out: notes, playbooks, recall, compact, hands.
    Returns the parts that are on (empty when the switch is off)."""
    block = _agent_block(config)
    if not _on_unless_off(config, "harness"):
        return frozenset()
    off = block.get("harness_off") or []
    if isinstance(off, str):
        off = [x.strip() for x in off.replace(";", ",").split(",") if x.strip()]
    return frozenset(HARNESS_PARTS) - {str(x).strip().lower() for x in off}


def explore_max_output(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.explore_max_output (default 6000, between 1500 and 16000): with agent.explore, the most a survey or key-findings reply may write,
    past the role's max_output (2026-12-06: the first real runs were cut at a max_output of 1500)."""
    try:
        return max(1500, min(int(_agent_block(config).get("explore_max_output") or 6000), 16000))
    except (TypeError, ValueError):
        return 6000


def explore_outputs(config: Optional[Dict[str, Any]] = None) -> Dict[str, int]:
    """The purposes whose calls may pass the role's max_output, and how far (RoutedModel.purpose_output): the explore survey and key findings."""
    n = explore_max_output(config)
    return {"survey": n, "findings": n}


def plan_first(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.plan_first (default false): in a prepared write the escalation model reads the evidence once and writes a short plan
    (the points to make and the traps to avoid); the primary model writes from it, the verifier decides, and a paragraph the
    primary cannot repair goes to the escalation model as in routing. The lead without its checking loop: the lead arms checked
    every claim and cost 6 to 8 yuan a databook for 8 to 11 accepted of 26 (2026-11-08). Off until entity_trial (arm 'planned')
    shows it helps."""
    return bool(_agent_block(config).get("plan_first"))


def tool_loop_on_repeat(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.tool_loop_on_repeat (default false): when a prepared write's draft fails the same way twice, hand the turn to the
    tool loop. On the client file the hand-over cost 0.3 to 0.9 yuan an account on the stronger model and finished one of four
    (2026-11-09); off, the write goes on to max_rejections and the draft reaches the deck with its rejected sentences marked."""
    return bool(_agent_block(config).get("tool_loop_on_repeat"))


def research(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.research (default false): a prepared write tells the writer what its evidence says nothing about (the rate and maturity of
    a loan, the ageing of receivables, a depreciation policy, what cash is made of) and lets it ask ONCE for up to
    agent.research_lookups read-only lookups (search_notes, get_account_components, adjustment_evidence, cross_account_evidence,
    read_source_block); what a search finds is filed as notes it may cite. When it still lacks something it does not hand the turn to
    the tool loop (0.3 to 0.9 yuan an account on the stronger model, one in four finished, 2026-11-09): the gap is written on the
    candidate and shown to the reader as a source gap. Compared with arm 'flash' on six books (124 accounts, 2026-11-17): the writer asked
    for no lookup at all (0 of 124), accepted accounts 120 against 120, accounts with a reason no note supports 20 against 22. Run
    by hand on four local books, the queries of the 17 gaps they have found a remark for 9, of which one says anything (a management
    remark on ageing): the workbooks mostly do not hold what the gaps ask for. Left off."""
    return bool(_agent_block(config).get("research"))


def repair_inference(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.repair_inference (default on): a draft that passes only as an inference, a reason with no note behind it, goes back to
    the writer once to cite the note or drop the reason, before the deck colours the sentence."""
    value = _agent_block(config).get("repair_inference")
    return True if value is None else bool(value)


def judge_binding(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.judge_binding (default on): a sentence the verifier refused only for how it READ the prose (the period or line a figure
    sits under, a make-up, a rest) is read by the agent on the last refusal, figure by figure, and Python holds the reading to the
    evidence. The stronger model reads when one is configured, else the writer's. Off, such a sentence ends orange, not cleared."""
    value = _agent_block(config).get("judge_binding")
    return True if value is None else bool(value)


def research_lookups(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.research_lookups (default 3, at most 6): the lookups one account's writer may ask for, in all."""
    value = _agent_block(config).get("research_lookups")
    ceiling = 12 if profile_open(config) else 6
    return max(0, min(ceiling, int(value))) if value not in (None, "") else (12 if profile_open(config) else 3)


def research_rounds(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.research_rounds (default 1, 3 under agent.profile: open, at most 6): with agent.research, how many replies of the writer may be a request for
    lookups before it must write (it was ONCE). The lookups in all are still agent.research_lookups."""
    value = _agent_block(config).get("research_rounds")
    return max(1, min(6, int(value))) if value not in (None, "") else (3 if profile_open(config) else 1)


def research_hands(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.research_hands (default false): with agent.research, the writer may also use the hands the survey has (map, grep, stages, read, lookup)
    and not only the five read-only lookups: it can look for a figure or a word anywhere in the workbook. What it finds is read-only context; a
    figure it writes still has to be a fact the account's contract holds."""
    return bool(_agent_block(config).get("research_hands"))


def adaptive_research(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.adaptive_research (default false, 2026-12-18, docs/agentic-fdd/PLAN.md C): the writer that may look (agent.research for an account, agent.nav_qoe_research for the two
    pages) works as an analyst. With enough evidence it writes at once; with a doubt it picks one lookup that tells the explanations apart, reads what came back, and decides whether to go
    on (another word, another tab, or stop). The lookups are offered whether or not knowledge.py lists a gap (the list becomes a hint), a repair may look too, every lookup's outcome is
    Python's (found, nothing found, refused, cut short, a repeat, no budget left), the same lookup is not run twice, and a reply that brings nothing new ends the lookups. A page may also
    name the cell an item's amount comes from (`source`): Python reads it and files it only when it can show the cell is the item's (a formula of the item reads it, its row holds the
    item's amounts in two periods read one way, or the row has the item's own name), of this entity (nav_qoe.confirm_leads). What was looked up, in what order and to what end is kept beside the findings (`.delivery.json`: account_research, bridge_research), never moving the deck's
    status. The lookups, rounds and hands are still agent.research_lookups, research_rounds and research_hands (a page's are nav_qoe_research's). Off: prompts, lookups and deck as before."""
    return bool(_agent_block(config).get("adaptive_research"))


def investigate_refusals(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.investigate_refusals (default false): a sentence the verifier refused is not sent straight back to the writer with the checker's
    message. The agent looks into it first, with the hands of the survey (map, grep, stages, read, lookup, and bind for a support), over up to
    agent.inquiry_rounds replies, and says for each sentence: the checker misread it (a reading Python holds to the evidence), a fact of the
    workbook contradicts it (a ref Python holds), or where the workbook backs it (a range bound as a support, whose facts the writer may then
    cite). What the agent says that Python cannot hold changes nothing. Replaces the one-shot readings of judge_binding and grade when on."""
    return bool(_agent_block(config).get("investigate_refusals"))


def inquiry_rounds(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.inquiry_rounds (default 4, 6 under agent.profile: open, at most 8): the replies one inquiry may take, the last of them the answer."""
    value = _agent_block(config).get("inquiry_rounds")
    return max(1, min(8, int(value))) if value not in (None, "") else (6 if profile_open(config) else 4)


def inquiry_max(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.inquiry_max (default 2, at most 4): the inquiries one account's write may start (the first refusal, and once more after a rewrite)."""
    value = _agent_block(config).get("inquiry_max")
    return max(1, min(4, int(value))) if value not in (None, "") else 2


def autoapply_wide(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.autoapply_wide (default false): before the paragraphs of a whole book are written every account's tab is read for a better layout (an
    item column and a category column, headings in the source) without a person pressing Apply: Python's own suggestion, or, for a tab with repeated
    labels and no suggestion, the agent's choice of the two columns. A reading moves labels only; every account's totals are read again after it
    and it is taken back, with the reason, when any moved. Unlike the harness's autoapply it does not wait for the tab to tie before the reading:
    a relabel can neither cause nor cure that, and the check that counts is the one after."""
    return bool(_agent_block(config).get("autoapply_wide"))


def overview_fit(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.overview_fit (default true since 2026-12-16, false turns it off): the executive summary of each statement is written to the size the template's summary band really holds
    (the exporter's own measurement of coSummaryShape, taken out of the generator so that the agent can ask it first) and not to the fixed 140
    characters. On the template of the machine this was written on the band holds 300 Chinese characters, and a summary written at less than half of
    what was asked is thrown away for a splice of each account's first sentence (overview.too_short). Where the band cannot be measured (no template,
    no shape, a band under one line) the size is the 140 it always was. The size is kept with the overview, and an overview written at another size
    is stale."""
    return _on_unless_off(config, "overview_fit")


def nav_qoe(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.nav_qoe (on unless the config says false, since 2026-12-16): the kill switch of the net-asset (NAV) and quality-of-earnings (QoE) sections. With it false the tick box "inc NAV&QoE"
    of the left panel and the "NAV & QoE" step of the review do nothing, the workbook is not searched for the two bridge tables and the deck is what it was. With it on the tick box decides
    per run, and a book that is not ticked is what it was: the search for the tables is made only for a ticked book or when the step is opened. Most databooks have neither table
    (2 of 23 had), so the search is by labels over frames the profile already read (workbook/bridges.py). It was false until 2026-12-16 (the owner: "merge NAV and QoE so the UI runs
    them"); what runs is the code's default, config.yml is not where it is set."""
    return _on_unless_off(config, "nav_qoe")


def nav_qoe_research(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.nav_qoe_research (default true, and only read when agent.nav_qoe is on): the writer of the NAV and QoE pages is told which items of the table have no reason in the evidence
    and may look for one in the databook itself, as agent.research and agent.research_hands do for an account: search_notes files what it finds (a remark beside an item, a note in
    a tab that breaks the item down) as a note a `cause` sentence may cite, and map / grep / read / lookup let it find the tab to search in. A sentence that begins with an item's
    name and passes the verifier is written under that item on the page, as the team writes a reason under each item (the owner, 2026-12-16: "let Hermes find the cause first, some of
    it is in the breakdowns"). A hit is the text of one cell and the verifier holds the sentence to it; an item the databook says nothing about gets no sentence and the delivery names it
    (BRIDGE_CAUSES_NOT_FOUND). False restores the pages as they were: no lookup, the brief and the prompt unchanged."""
    value = _agent_block(config).get("nav_qoe_research")
    return True if value is None or (isinstance(value, str) and not value.strip()) else bool(value)


def pages_research(config: Optional[Dict[str, Any]] = None) -> bool:
    """What the controller is given: the pages exist (agent.nav_qoe) and agent.nav_qoe_research. It is a flag here and not two reads in workspace.py because only this module and
    agent/nav_qoe.py may read agent.nav_qoe (test_bridges.TheFlag)."""
    return nav_qoe(config) and nav_qoe_research(config)


#: the team's reading of where 亿元 begins on the NAV and QoE pages (1.23亿元 for 12,300万, 800万元 stays 万元). It is the code's own default since 2026-12-16 (the owner: a
#: settled value is not a setting of the machine); a machine that wants the pages as they were writes 0.
NAV_QOE_YI_FROM = 100_000_000.0


def nav_qoe_yi_from(config: Optional[Dict[str, Any]] = None) -> float:
    """agent.nav_qoe_yi_from (default 100000000 = the team's reading, 0 = never): the amount, in yuan, from which the NAV and QoE pages write 亿元 (two decimals) and not 万元, as the
    team's pages do (1.23亿元 for 12,300万, 800万元 stays 万元), and below 10,000 yuan whole yuan. Both the page's own lines and the brief the writer is given follow it; the
    verifier already reads 亿元 against the table's cells (1.23亿 passes for 123,000 千元, 1.24亿 is refused). It was 0 (never) until 2026-12-16: the company's run of 2a566c5 still
    wrote 万元 because the key was not in that machine's config, and the owner asked for a settled value to live in the code. Only the two pages read it, and they exist only with
    agent.nav_qoe and the tick, so a book without them is what it was. A key that is not there or is empty is the default; a value that is not a positive number (0, a negative,
    a word) is 0."""
    value = _agent_block(config).get("nav_qoe_yi_from")
    if value is None or (isinstance(value, str) and not value.strip()):
        return NAV_QOE_YI_FROM
    try:
        value = float(value)
    except (TypeError, ValueError):
        return 0.0
    return value if value > 0 else 0.0


def nav_qoe_band(config: Optional[Dict[str, Any]] = None) -> str:
    """agent.nav_qoe_band ("python" by default, "model" = the pages as they were): who writes the three sentences under a page's title. "python" writes them from the table's cells,
    in the order the team's own page has them (bridge_slides.python_band: QoE the table / EBITDA and its margin in every period / the illustrative adjustments it lists; NAV the
    adjustments / the net assets before and after / the other considerations), and asks the model about a page for the reasons alone: when a person's remark for it is in the brief (the remark is what
    only a person knows), and, since 2026-12-17, when an item of the table has no reason beside it and agent.nav_qoe_research is on (nav_qoe.pages_to_ask). The owner's decision of 2026-12-16 was open; this is the recommendation, taken after three runs gave three different third sentences (a subtotal and the tax
    exposure called adjustments, the management figure dropped) and a model that never looked anything up (0 lookups in every run). "model" writes the pages as before. Only the two
    pages read it, and they exist only with agent.nav_qoe and the tick. Anything but "model" is "python"."""
    value = _agent_block(config).get("nav_qoe_band")
    return "model" if isinstance(value, str) and value.strip().lower() == "model" else "python"


def parallel(config: Optional[Dict[str, Any]] = None) -> int:
    """agent.parallel (default 1 = one account after another, at most 8): how many accounts of a book are written at the same time. Each account is
    its own task (a fresh memory, its own contract); the model-call budget is shared and counted under a lock, the results are put in the order of
    the accounts, and the page is told of each from the thread that asked."""
    value = _agent_block(config).get("parallel")
    try:
        return max(1, min(8, int(value))) if value not in (None, "") else 1
    except (TypeError, ValueError):
        return 1


def seed_facts(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.seed_facts (default false): in a prepared write Python writes the balance and movement sentences and the model adds
    the rest. Off until a paid comparison (entity_trial.py, arm 'seeded') shows it helps."""
    return bool(_agent_block(config).get("seed_facts"))


def review_meaning(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.review_meaning (default false): a verified paragraph with something only a reader can judge (a cause, notes, a basis
    caveat, part-year figures) is read once by the escalation model for meaning. Needs agent.models.escalation."""
    return bool(_agent_block(config).get("review_meaning"))


def review_marks_only(config: Optional[Dict[str, Any]] = None) -> bool:
    """agent.review_meaning: mark -- the review marks what it objects to and changes nothing: each objection colours its sentence
    orange in the deck with the reviewer's reason, the paragraph stays in. The repair mode (true) sends objections back to the
    writer and leaves an unsettled paragraph out of the deck. On the client file (2026-11-10) all ten wrong sentences a review
    found were meaning errors Python cannot see (a shareholder's capital, raw lines as the adjusted make-up, a gross loan as the
    long-term part, a note's broad period against its detail, a cause that cannot carry the movement), and every one was black."""
    return str(_agent_block(config).get("review_meaning") or "").strip().lower() == "mark"


def _number(value: Any, kind=int) -> Optional[Any]:
    """0, '' and None mean 'no cap'; anything else must be a number."""
    if value in (None, "", 0, 0.0, False):
        return None
    return kind(value)


def agent_limits(config: Optional[Dict[str, Any]] = None, *, max_model_calls: Optional[int] = None):
    """The caps that span a whole working session: every role, every turn, every attempt (routing.SharedBudget)."""
    from .routing import Limits
    block = _agent_block(config)
    return Limits(max_calls=max_model_calls if max_model_calls is not None else _number(block.get("max_model_calls")),
                  max_tokens=_number(block.get("max_session_tokens")), max_seconds=_number(block.get("max_session_seconds"), float),
                  max_cost=_number(block.get("max_session_cost"), float), max_escalations=_number(block.get("max_session_escalations")))


def agent_policy(config: Optional[Dict[str, Any]] = None, *, mode: Optional[str] = None):
    """single (default) or escalate. The environment (FDD_AGENT_ROUTING) and an explicit `mode` win over the file."""
    from .routing import Policy
    block = _agent_block(config)
    chosen = (mode or os.environ.get("FDD_AGENT_ROUTING") or block.get("routing") or "single").strip().lower()
    if chosen not in ("single", "escalate"):
        raise ValueError(f"agent.routing must be 'single' or 'escalate', not {chosen!r}")
    defaults = Policy()
    tasks = block.get("escalate_tasks") or []
    if isinstance(tasks, str):
        tasks = [t.strip() for t in tasks.split(",") if t.strip()]
    return Policy(mode=chosen, escalate_after=int(block.get("escalate_after", defaults.escalate_after)),
                  max_escalations_per_turn=int(block.get("max_escalations", defaults.max_escalations_per_turn)),
                  handoff_max_tokens=int(block.get("handoff_max_tokens", defaults.handoff_max_tokens)),
                  escalate_tasks=[str(t) for t in tasks],
                  max_input_tokens=max(1, int(block.get("max_input_tokens") or defaults.max_input_tokens)))


def role_config(config: Optional[Dict[str, Any]], role: str) -> Dict[str, Any]:
    """{'provider', 'model', 'thinking', 'reasoning_effort', 'max_output'} configured for a role under agent.models; empty strings
    (and None for max_output) when unset."""
    entry = ((_agent_block(config).get("models") or {}).get(role)) or {}
    return {"provider": str(entry.get("provider") or ""), "model": str(entry.get("model") or ""), "thinking": str(entry.get("thinking") or ""),
            "reasoning_effort": str(entry.get("reasoning_effort") or ""), "max_output": _number(entry.get("max_output"))}


def parse_role(text: str) -> Dict[str, Any]:
    """'provider::model' (the form compare_models.py uses), or a bare provider."""
    provider, _, model = str(text or "").partition("::")
    return {"provider": provider.strip(), "model": model.strip(), "thinking": "", "reasoning_effort": "", "max_output": None}


def price_for(config: Optional[Dict[str, Any]], provider: str, model: str):
    """(price_in, price_out) in yuan per million tokens from the model's available_models entry, or None. Never a built-in
    table and never another provider's price: a model whose price nobody wrote down has no cost, not a borrowed one."""
    block = _config(config).get(provider)
    for entry in (block.get("available_models") or []) if isinstance(block, dict) else []:
        if isinstance(entry, dict) and str(entry.get("id")) == str(model) and entry.get("price_in") is not None:
            return (float(entry["price_in"]), float(entry.get("price_out") or 0.0))
    return None


def cached_price_for(config: Optional[Dict[str, Any]], provider: str, model: str) -> Optional[float]:
    """price_cached_in (yuan per million) for input the provider reports as served from its prompt cache, or None. Only what the
    entry says: with none, cached input is priced at the full price_in and the books say so; no discount is assumed."""
    block = _config(config).get(provider)
    for entry in (block.get("available_models") or []) if isinstance(block, dict) else []:
        if isinstance(entry, dict) and str(entry.get("id")) == str(model) and entry.get("price_cached_in") is not None:
            return float(entry["price_cached_in"])
    return None
