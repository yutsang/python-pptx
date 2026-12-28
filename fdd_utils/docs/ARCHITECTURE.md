# Architecture

FDD Agent is one agent loop over local tools. One model, chosen by the person, writes a whole report in one conversation. Python holds
the workbook's figures, the evidence behind every sentence, the template and the delivery decision. The design follows the Hermes Agent
pattern (a single loop, a tool registry, a persistent session, context management) with tools written for a databook and a deck. No agent
framework, second model or outside service is used.

## The shape

```
 page (ui/page.py)        command line (cli.py)
          \                  /
           product.py                    start_report, run_report, export_report, open_report, cancel, add_remark ...
               |
   runtime/loop.py  run_agent            the only place a model's decision becomes an action
      |                    |
 runtime/provider.py   runtime/registry.py
 one model, native     checks a call, runs the tool, records it
 calls or JSON             |
      |                 tools/           17 tools: workbook, evidence, report, template, hand-over
 ai/client.py              |
 the one SDK call      report/session.py ReportSession: source, evidence ledger, report, conversation, trace
 (counted, and             |
 refused offline)      report/render.py  trial deck, measurement, marks, delivery decision, export
                           |
                       pptx/  workbook/  sources/  ai/      the copied deterministic layers
```

The page and the command line call the same functions of `product.py`. There is one runner. A native tool call and a JSON action object are
read into the same `Turn` and go through the same registry, permissions, session and loop.

## Who decides what

| The agent decides | Python holds |
|---|---|
| what to read, in what order, how far to look | reading the workbook: visible sheets only, the entity's own figures |
| how an unfamiliar tab or header is to be read (`propose_mapping`, `pin_evidence`) | whether that reading ties to the Financials; a reading that does not tie is not kept |
| what is material, what gets a line and what gets none (`leave_section`) | the Financials as the authority for an account's total |
| which figures a sentence uses, and the words around them | printing every figure from its evidence, with its unit, scale and period |
| the cause it gives, and whether that is the databook's or its own reading | that a cause names a source or is printed as an inference |
| going back to a section it wrote when something later changes it | which refs are still valid after the workbook was read again |
| the summary, the QoE and NAV bands and item reasons | the bridge tables and their tie to the statements |
| what to shorten, which table to show, when the pages work | measuring the trial deck; drawing on the template; the delivery status |
| when to hand over, and what it leaves open | the budget, the stop button, the session on disk |

Python does not choose the next tool, force a lookup, require a sentence about a given line, or rewrite a paragraph.

One question is neither's: which of the names in a workbook are the report's own company. Where the workbook leaves it open a person
answers before anything is read, and neither the agent nor Python can change the answer.

## The loop

`run_agent` starts a conversation with a short brief (`runtime/brief.py`) and the task (workbook, entity, language, the sections, the
person's instructions and remarks, the budget). The brief names no account, no threshold and no order of work. Guidance of that kind is in
`playbooks/`, which the agent reads when it wants to (`read_playbook`).

Each turn: the model's reply is read, its tool calls are run by the registry in order, each result goes back into the conversation, and the
session is saved. The run ends with one of these statuses.

| Status | Meaning |
|---|---|
| `submitted` | the agent handed the report over (`submit_report` accepted) |
| `budget` | model calls, tokens or minutes ran out; the report is saved as it stands |
| `cancelled` | a person pressed Stop; the call in flight finishes, later calls of the turn are answered `NOT_RUN` |
| `provider_error` | the provider failed after its retries, or refused a request for its rate limit for ten minutes |
| `workbook` | the file was changed while the run went on and could not be read again, or it is no longer clear whose its tables are |
| `offline` | a provider was attempted while the offline switch was on; nothing was sent |
| `format` | more than three replies in a row could not be read |
| `idle` | the model called no tool in six replies in a row and did not hand over; after the third it is told where the report stands |
| `no_progress` | twelve turns in a row brought nothing new; after three, six and nine of them those turns are taken out of its view and it is told what it has been calling, how that ended, why the last text of a section was refused, and which sections are not dealt with. |

Every status leaves a session that can be opened, exported or continued. A run that did not end `submitted` gives a deck marked
`RUN_INCOMPLETE`.

**A run goes on by itself.** `format`, `idle` and `no_progress` are not for a person to decide, so the first time one of them is reached the
run begins a new conversation from the report as it stands and the digest, and goes on (`loop.py`, `goes_on`). It does so again as long as
the last new conversation brought a further section (in a rewrite: changed one more of the sections it is about, `session.left`), and ends
with that status when it did not. The calls, tokens and minutes stay those of
the run. The other endings wait for a person: the budget, the service, the file, Stop.

**A service that does not take the request.** `runtime/provider.py` alone sends a request again; the SDK's own retries are off, so each
refusal is in the log. A rate limit (429, or a gateway's 5xx that hands one on) is waited for 5, 10, 20, 40 and then 60 seconds, or as long
as the service asks when that is longer, at most ten minutes for one request. That time is not taken from the run's minutes up to as much
again as they are, so a run of 60 minutes that is refused all the time ends within two hours. The report's file keeps one line for each kind
of refusal (`provider.py::in_short`). A 429 whose code is an
unpaid bill, a used budget or a missing purchase, or whose words say that the account or its plan is closed, ends the run at once.
`insufficient_quota` is the limit of a minute with one provider and the end of the credit with another: a service that has not answered in
this run yet is given about two minutes for it, one that has is waited for like any limit. Right before each time a request leaves, the
first and any after it, Stop is looked for and so is the file (`loop.py::ready`): a workbook saved meanwhile is read again, and the
conversation with it, before anything is sent. A timeout, a dropped connection or a 5xx is tried four times more
(`agent.model_settings.retries`), 2, 4, 8 and 16 seconds apart. Anything else ends the run at once. Stop is looked for while it waits.
`review` prints how often it was refused, how long was waited, how large the requests were and what the answer's headers say of the limit.

**Whose answer it is.** The certificate of the service is checked before anything is sent (`ai/client.py::tls_of`), against what the machine trusts, what httpx brings, and the `ca_file` of the
provider's block. One that cannot be verified ends the run at its first request, with nothing sent and nothing tried again, and the message names the two keys (`ca_file`, `verify_tls`).

**Protocol.** `auto` asks for native tool calling. If the gateway refuses the `tools` parameter on the report's first request, the provider
goes on with the JSON action protocol (`{"say": ..., "calls": [{"tool": ..., "args": {...}}]}`) and records that it did. A reply that
cannot be read is answered with what was wrong. A reply cut at the output limit (`finish_reason: length`) is told so. When such a reply called
no tool, only its first 300 characters stay in the conversation, and what the model asks next is answered in full even if the same answer is
still in view: a model that repeats itself does it again when it reads itself. The log has more of it. Turns that brought nothing (refused calls,
the same answer again, of any tool: a section written as it stood, a hand-over turned back with the same list) leave the conversation for the same reason, every third such turn, and a run that ended `no_progress` is continued without
them (`runtime/loop.py::_drop_attempts`); the log keeps them all.

**Context.** The whole conversation is on disk. What the model is sent is bounded (`agent.context_tokens`, 120,000 by default, held against
an estimate of the conversation and the tools, put right by what the provider counted in the last request): past it the oldest tool results
are replaced by a line saying what they were, and Python adds a digest of the session's state. If that is not enough the model's long texts
are cut to their beginning, then the latest results go as well (an answer it has not read yet says that it did not fit), and at last the
conversation begins again from the report and the digest, as it does for a run that goes on by itself. No request is sent that is larger by that count; what the provider counts can
differ from it by what an estimate misses in the newest part. Refs the model was shown stay citable, because that is recorded in the ledger
and not in the conversation.

**Budget.** `agent.budget`: 200 model calls, 12,000,000 tokens, 60 minutes for one run; a person who presses Continue
starts another with as much. A guard against a run that does not end. It is not a plan of the work, and nothing is rationed per account.

**Tokens a minute.** `agent.tokens_per_minute`, 800,000 by default: a request that would take the last 60 seconds over it is held back until
it does not (`runtime/budget.py::pause`), and that time is waiting as above. All runs of one process count together per model, so a run
continued at once counts what the one before it asked; two processes do not know of each other. A request takes its room before it is sent,
so two reports that ask at the same moment do not both find the minute empty, and one that waits goes as soon as a request that is not
answered gives its room back. The page counts it down. A refusal of the service is still waited for, as above: other people's requests count
against the same limit. `check` prints the numbers in force and which of them config.yml sets.

## Evidence, and how a sentence is held to it

Every figure and note has a ref, per account: `F#` a fact of the evidence contract, `D#` a figure Python derived, `N#` a note or remark,
`C#` something `compute` worked out, `X#` cells the agent pinned. QoE and NAV are accounts of their own (`__QoE__`, `__NAV__`).

A paragraph does not contain amounts. It contains handles, and Python prints them:

```
The balance stood at {{F3}} as at {{F3|period}}, {{C1|down}} from {{F1}}. It comprised {{F5|name}} of {{F5}} and {{F4|name}} of {{F4}}.
```

A date, a line's name and the date a change is measured from are handles too (`|period`, `|name`, `|base`): Python prints them from the
evidence and checks where they stand, next to a figure they belong to. It reads none of the words in between.

Printing a paragraph is more than filling it in (`handles.compose`, since 2026-12-23). A change prints its direction where its clause has not said it ("较2023年末{{D1|down}}"
comes out as "较2023年末减少126.0万元"); a line's name in a bracket right behind the same name is printed once; an amount a note has in thousands is written the way the page writes
amounts. The list of words this looks for decides whether a direction is printed, never which one: that is the evidence's, and the handle's form has to agree with it. A
clause that can be read as measuring either date against the other gets no word, and the mark `DIRECTION_NOT_PRINTED` tells the writer to say it. A saved paragraph that prints
otherwise today is printed anew when it is checked; what a person had accepted of it then has to be read again, and the delivery and the log say so.

`write_section` prints the handles, checks every paragraph and answers with the printed text and its marks. If one paragraph is refused,
nothing is written and the answer says why, paragraph by paragraph.

| Refused | Why |
|---|---|
| `BAD_HANDLE`, `BAD_REF`, `NO_SUCH_REF`, `UNKNOWN_ACCOUNT` | the handle cannot be read, or names nothing |
| `NOT_READ` | the ref was never shown to the model in this session |
| `STALE_REF`, `SOURCE_CHANGED` | the workbook was read again and the ref is not what it was |
| `NOT_THE_FINANCIALS_FIGURE` | an account's total is stated from a figure that is not the Financials' |
| `WRONG_DIRECTION` | "up" on a movement that went down |
| `PERIOD_MISMATCH` | a date in the sentence, typed or printed by a handle, is not the date of a figure of that sentence |
| `DATE_NOT_BESIDE_ITS_FIGURE` | figures of more than one date in a sentence, and a date that does not stand next to its own figure |
| `NOT_ITS_ENDS`, `CHANGE_WITHOUT_ITS_BASE` | a change set beside a figure it does not run between, or printed with nothing that shows what it is a change from |
| `NAME_NOT_PRINTED`, `NAME_NOT_BESIDE_ITS_FIGURE` | a line, or another account, printed without the databook's name next to it; a name next to a figure of another line. A line may be named with no figure of its own ("mostly A, of which B was 5") when the figure has its own name right before it |
| `UNTRACED_FIGURE` | an amount typed by hand that no cited evidence holds |
| `TEXT_NOT_A_FIGURE`, `NOT_COMPUTABLE` | a note cited as an amount; arithmetic the inputs do not allow |
| `REASON_STATUS_REQUIRED`, `REASON_WITHOUT_SOURCE`, `NOT_A_REASON_SOURCE`, `BAD_REASON` | a cause with no status, no source, or a figure offered as its proof |

A paragraph that is written can still carry a mark for a person, coloured in the deck.

| Mark | Colour | Meaning |
|---|---|---|
| `ACCOUNT_NOT_TIED`, `DETAIL_NOT_TIED`, `PIN_DOES_NOT_TIE` | orange | the figure is real, and it does not tie to what it should. Of a breakdown that does not add up, the lines of a sum the agent worked out (`compute`) that comes to the total do tie: they carry `DETAIL_TIED_BY_A_SUM` (no colour), which names the sum |
| `FIGURE_AS_READ`, `PIN_UNIT_NOTE` | orange | pinned cells whose unit or period nothing confirmed |
| `FROM_ANOTHER_SHEET` | orange | a figure pinned from a sheet Python mapped to no account: what it is, is the agent's reading, tie or no tie |
| `UNTRACED_DATE`, `UNTRACED_NUMBER`, `TYPED_SIGN` | orange | a date, a count or a sign typed by hand |
| `TYPED_BY_PERSON`, with `UNTRACED_FIGURE` | orange on the figure | a person typed the paragraph: it is kept as typed, and an amount in it that no evidence holds is marked |
| `DIRECTION_NOT_PRINTED` | orange | a change printed as an amount alone: its clause can be read as measuring either date against the other, and does not say which way |
| `MORE_THAN_THE_TOTAL` | none | the lines of an account a sentence names add up to more than the account, whose total the paragraph prints: told to the writer, who may have said "of which" |
| `NAME_WITHOUT_ITS_FIGURE` | none | a name printed with no figure of its own before the name and figure of another line: told to the writer and kept in the lineage. "Mostly A, of which B was 5" is right and "A and B were 5" is not, and only reading tells them apart |
| `REASON_INFERRED` | blue | the cause is the agent's reading of the figures |
| a paragraph that no longer holds after the workbook changed | red | blocks delivery |

Pinning has its own refusals: `UNIT_UNKNOWN`, `PERIOD_CONFLICT`, `OTHER_ENTITY`, `FINANCIALS_SHEET`, `HIDDEN_SHEET`, `HIDDEN_CELLS`,
`NOT_A_FIGURE`, `EMPTY_RANGE`. Of the Financials sheet one cell can be pinned: the figure of a line no tab was found for, in a column the
report follows, so that a summary can say it. A pin that ties to a ref has its unit and its period confirmed by that tie: an equal amount of the same period, which is not
proof that it is the same item. One that ties to nothing can be cited and is printed with `FIGURE_AS_READ`.

What Python cannot check is stated in `LIMITS.md`: that a cited remark really says what the sentence claims, and that the words around a
handle describe the figure's own line.

**What of a workbook is read.** A workbook can hold several companies, a tab each or several on one tab, and it can hide rows and columns.
`workbook/scope.py` decides once, for a workbook and the company the report is on, what of it is this report's, and hands every reader its
frames. A cell keeps its Excel address in them.

| Frame | What is left out | Who reads it |
|---|---|---|
| own cells (`own_frames`) | the cells of other companies | Python, for what it computes: an account's total and lines, the tie to the Financials, the statements |
| shown cells (`visibility.shown` of those) | what the sheet hides, too | whatever becomes words or a ref for the agent or the deck: the sheet map, a read, a search, a label, a note, a supporting table, a pin |

`workbook/titles.py` reads whose a table is: from its title, known by where it stands, or from the column or header row of a table that
names several companies. `scope.settle` says which of those names the report's company goes by. It does so alone only where nothing is
open: the tables name nobody, the name the person typed is written on them, or there is one name and it is the workbook's own. Everywhere
else it raises `EntityError` with a suggestion (from the name on the Financials, the totals that come to it, or the number of tables), and
the page or the command line asks. The answer, `own`, is kept with the session. The Financials sheet comes through the same door
(`scope.statements`), whichever workbook it is in. Each frame says what it leaves out, so a tool can say that something is there and why it
is not read. `LIMITS.md` has the rules one by one.

Two tests hold this for code that is not written yet. `test_scope.WhoOpensTheFile` has the list of the functions that open a workbook, each
with what for, and fails on one that is not in it. `test_scope.Sent` runs a scripted agent over workbooks with hidden cells, with two
companies and with the Financials of another file, and looks through everything the model was sent for a text or a figure that stands only
in what was left out. `dev/sweep_books.py` looks through the tools' answers on a folder of databooks in the same way.

**A conversation belongs to one reading.** `session.reading()` stands for the files, the names of the company and the code. When a run
starts on another reading than its conversation was held on, or the file has changed while a run goes on, the conversation begins again. The
file is looked at before every request, after the tools have run, so what two tools answered from two readings goes to no model. What the
agent wrote before and this reading does not vouch for is taken out of the report for the length of the run (`session.set_aside`): a
paragraph whose sources no longer hold, and one that cites none, with their section. The agent is told that there was something, and the
person finds it again when the run is over.

## The delivery decision

`report/render.py decide()` reads the report and gives `ready`, `review_required` or `blocked`. The agent's `submit_report` does not set the
status. The findings come from the selection and the Financials tie-out, the reading of the workbook (`LEFT_OUT_HOLDS_ITS_FIGURES` for a
person to look at, and `ENTITY_NAMED_OTHERWISE` when nobody was asked; `LEFT_OUT_OF_THE_READING`, `STATEMENTS_HIDE_CELLS`, `DOES_NOT_BALANCE`, `HIDDEN_ROWS`,
`HIDDEN_COLUMNS`, `BRIDGE_HIDDEN_ROWS` to know; `PERIOD_OF_ANOTHER_STAGE`, `TAB_ENDS_EARLIER` and `BRIDGE_NOT_CONFIRMED` for a person to
look at), the report check (a section not dealt with, an open item, a person's flag, stale evidence,
marks nobody accepted), the layout (`LAYOUT_OVERFLOW`, `LAYOUT_OVERLAP`, `LAYOUT_TEXT_NOT_FOUND`,
`LAYOUT_TEXT_NOT_AS_CHECKED`, `LAYOUT_TABLE_NOT_DRAWN`, `LAYOUT_NOT_PREVIEWED`,
`MARK_NOT_SHOWN`, `BRIDGE_ITEM_WITHOUT_REASON`, `BRIDGE_COMMENTARY_TRIMMED`) and the run itself (`RUN_INCOMPLETE`, `WORKBOOK_CHANGED`,
`OFFLINE_DEMO_MODEL`, `STAND_IN_TEMPLATE`, `WRITTEN_BY_HAND`, `NO_COMMENTARY`).

A deck that is not `ready` is named `_REVIEW` or `_DRAFT-BLOCKED`. Beside every deck: `.delivery.json` (the status and every finding) and
`.lineage.json` (each paragraph with the refs it cites and where each ref sits in the workbook). A mark a person accepted on the page stays
in the lineage and is no longer coloured.

## Template and layout

`read_template` gives the pages of the template, the commentary slots of each with the lines and characters they hold in the report's
language, and how accounts flow through them. `preview_report` renders a trial deck with the same renderer the export uses and measures it
with the product's inspector: how full each slot is, which accounts start or continue in it, which breakdown tables were drawn, and every
overflow with the accounts in that slot and what each holds there. The agent then shortens, hides a table, or leaves less in the statement,
and previews again. A box the renderer set to shrink (a slot past its tail tolerance by the renderer's count of lines) is an overflow
too, whatever the inspector's own count says, and the finding says what was asked of PowerPoint: the font size of a page is not changed
without the agent and the person being told.

The trial deck is also read back. Each account's commentary is taken from the commentary boxes of the slides, in reading order, and set
against the text Python checked: letters and digits of the checked text that are on no slide are `LAYOUT_TEXT_NOT_AS_CHECKED`, with how
many and where they start. The renderer keeps a capped commentary beside a breakdown table it draws, and takes a "set out below" out of
an account whose table it does not draw; neither was said before the acceptance of 2026-12-22. A breakdown table is reported `drawn`
only when the deck-wide choice kept it and the packer could place it: a table that fits no slot with the commentary its account has is
`not drawn`, with the reason, and is `LAYOUT_TABLE_NOT_DRAWN` when the agent had asked for it (`table: show`).

The renderer is the first product's, copied: the company template and its masters, native editable tables, the packing of accounts into
slots and continuation pages, the summary band, the QoE and NAV pages. Six rewrites that used to repair a model's typed figures after the
fact are not applied here, because a paragraph is checked as printed and nothing may change it afterwards.

The measurement uses the renderer's own font metrics. Only real PowerPoint knows where the lines break.

## The session on disk

**A report open in two places.** Every page and every command holds the whole report and saves the whole of it. So whoever changes one first takes the lock on its folder
(`ReportSession.hold`: a run from beginning to end, a person's change for a moment), takes over what was saved since (`catch_up`), and then saves. Somebody else gets a plain sentence
meanwhile. A save that would go over another copy's is refused (`SavedElsewhere`). An export waits for nobody: while a run goes on it is the deck of what the run had saved.

`fdd_utils/data/sessions/<id>/session.json` holds the source's identity and version, the report (sections, paragraphs, marks, remarks, open items),
the evidence ledger's state (which refs were shown, computed and pinned), the conversation, the trace, the runs and the budget spent.
`events.jsonl` beside it has every turn and every tool result in full. A session is saved after every turn.

When the workbook on disk has changed, the next run or export reads it again, every ref is re-resolved, a paragraph whose figures moved is
marked, and the delivery carries `WORKBOOK_CHANGED` until a whole-report run hands over again.

Opening a session for reading and export calls no model. A partial rewrite (`continue --sections ...`, or the page's rewrite) lets the
agent change only the sections named and their summary.

## The page

`ui/page.py` draws. It calls no model and holds no figure. `ui/runner.py` does the work in a thread of its own, in three phases: the
workbook is read, the agent runs, the deck is made. The page looks at it once a second and redraws that part only.

`ui/record.py` turns the session's log into the steps a person reads. A step is `LLM` (what the model said, and its reasoning when the
provider returns it), `CODE` (what a tool of this product did, what it answered, or why it refused) or `YOU` (what a person asked for or
typed). It reads `events.jsonl` as the file grows, so the record of a run made from the command line, or of one long over, is the same
record. It works nothing out that the log does not say. `ui/look.py` holds how things look: light, whatever the browser is set to.

`ui/settings.py` holds the colours, the font and the settings of the server, and puts them in place when the page is first drawn: there is no `.streamlit`
folder to copy along.

The page shows one report. Its address carries a random key, kept in the session's folder (`page_key`), and a refresh finds the report by
it. No list of saved reports is drawn: on a machine that several people reach, one person's report is not another's to come upon. The one who runs a server gets
its usage and logs by uploading the code of the day (`usage_ledger.admin_code`), which is made from the date and a secret of `config.yml`
(`admin.unlock_secret`, or the API keys): the source is public, so there is no secret in it to fall back on.

## What was left with the first product

The first product stood in this folder until 2026-12-23. Its code is at `1586f25`.

The first product's `agent/` package had 38 modules. Five are here, the ones that read a workbook: `session`, `layout`, `tab_context`,
`explore`, `state`, now under `sources/`. The inventory part of `graph.py` became `sources/survey.py`, and the arithmetic
and number-reading part of `ai/claims.py` became `ai/figures.py`.

Not brought along, because what they decided is now the agent's to decide through tools:

- `book.py`, `workspace.py`: the order of the report, a fresh memory per account, the stages of a run.
- `controller.py`: the prepared write, the must-address list, required refs, the repair rounds and the refusal of an account.
- `knowledge.py`, `playbooks.py`, `editorial.py`, `lengths.py`: what must be said about which account, and how long.
- `graph.py` (the search), `harness.py`, `inquiry.py`, `findings.py`, `dispatch.py`: Python's own search for every unexplained line and the second
  model that supervised it.
- `routing.py`: several models with roles. One model writes a report here.
- `ai/claims.py` (the verifier of free sentences): the code that guessed which figure, period, subject and cause a sentence meant. A
  sentence here names its figures.
- `flag.py` and about forty `agent.*` keys. This product has four settings under `agent`: `budget`, `context_tokens`, `tokens_per_minute`, `model_settings`.

Which file was copied, and what was changed in it and why, is in `fdd_agentic_v2/docs/PROVENANCE.json` at `1586f25`: 59 copied (25 untouched, 34
changed), 2 derived, 46 written for this product. The record was not carried on past that commit: with the first product gone there is nothing
to keep in step with.

## When a databook defeats the agent

Look at what the run did first (`python -m fdd_utils review SESSION`, then `trace SESSION --full`). Then, in this order: a tool that reads better or answers more
clearly; a clearer brief or playbook, for every databook; a hard check, only when a wrong figure could reach a reader. A rule for one
databook, one account or one model's habit does not belong in this code, and a single run of one model is not a reason to move a decision
back into Python.
