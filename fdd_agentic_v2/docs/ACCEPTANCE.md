# Acceptance: how each item is shown

The owner's acceptance sheet has seven parts, A to G. This page says, for each, which command shows it, what the command costs, and what
its output has to say. A to D are free and are done. E and F call a real model and wait for a go-ahead.

| Part | What it is | Cost | State |
|---|---|---|---|
| A | runs on its own; the first product untouched | free | shown by the gate, and by hand in a clean folder |
| B | what the agent does with a databook | free | shown by the gate, with a scripted model |
| C | financial safety | free | shown by the gate |
| D | the page and the deck | free | shown by the gate; real PowerPoint not yet |
| E | three known situations on a real model | paid, small | not run |
| F | one real databook through the page | paid | not run |
| G | what is handed over | free | listed at the end |

## The gate (A to D)

```
python run_gate.py
```

Free. About a minute on the development Mac, with a progress bar. The tests of six modules are handed out one at a time to several
processes, each with the offline switch on and away from this machine's `config.yml` and template. It passes when it ends with:

```
provider requests sent: 0
GATE PASSED
```

A few tests attempt a provider on purpose, to show that the switch counts the attempt and refuses it. The gate reports those attempts apart.
`python run_gate.py --only safety` runs one module; `--json FILE` keeps the full result.

A scripted model stands in for the model in every test. It is not a model: it chooses its next call from what the tools answered, by
rules written for the test. The gate therefore shows what the runtime does with an agent's decisions. How well a real model decides is
part E.

## A. On its own

| The sheet asks | Shown by |
|---|---|
| nothing that ships imports the first product, or anything `requirements.txt` does not install | `tests.test_independent.OnItsOwn` |
| a provider is called from one place and the model is asked from one place | `OnItsOwn.test_a_provider_is_called_from_one_place_and_the_model_is_asked_from_one_place` |
| every file is accounted for: copied as it was, copied and changed (with the reason), derived, or written here | `tests.test_independent.TheRecord`, `docs/PROVENANCE.json` |
| the package holds nothing private, and a private file among the chosen ones stops the build | `tests.test_independent.ThePacker` |
| unpacked in a folder outside the repository, with no path to the first product: `check` passes, `import fdd_utils` fails, `demo` makes a deck, `export` makes it again, the page makes a report and opens it again | `tests.test_independent.InACleanFolder` |

By hand, the same thing:

```
python make_package.py
```

Unpack the zip it names anywhere outside the repository, then in that folder:

```
python -m pip install -r requirements.txt
python fdd_agent.py check
python fdd_agent.py demo
python -m streamlit run fdd_app.py
```

`check` ends with `check passed`. `demo` ends with `provider requests this process: 0 attempted, 0 sent` and names a deck under
`data/output/`. The page opens on the form of a new report. With no key in `config.yml` it offers the offline analyst, and
`python fdd_agent.py demo-databook demo-databook.xlsx` writes a workbook to upload.

The first product is untouched when `git status --short` and `git diff --stat` in its repository read the same before and after the
work, with this folder as the one new untracked entry.

## B. What the agent does

`tests.test_agent_behaviour`. Every case goes through `product.run_report`, the provider adapter, the registry and the session a real
model uses.

| Case | Class | What is asserted |
|---|---|---|
| B1 unknown detail | `B1UnknownDetail` | the answer is in a table beside the schedule; the agent reads the grid, pins the cell, cites it. A second version of the book changes what is written |
| B2 new table shape | `B2NewTableShape` | a tab no rule describes is proposed as a Financials line and kept because it ties; one that does not tie is taken back; a schedule in yuan is pinned against the line it equals |
| B3 cross-account | `B3CrossAccount` | a note under one account sends the agent back to an account already written and to the summary; without the note the same analyst revisits nothing |
| B4 data is enough | `B4DataSufficient` | an account, and a whole report, written with no lookup, and nothing asks for one |
| B5 no answer | `B5NoAnswer` | the figures are written, the question is left open, a same-amount line elsewhere is not borrowed |
| B6 layout feedback | `B6LayoutFeedback` | the trial deck names the accounts in the overflowing slot with what each holds; the agent shortens; a long statement runs on to continuation pages |
| B7 recovery | `B7Recovery` | unreadable replies, broken arguments, refused paragraphs, repeated calls, a stop by a person, the budget, a provider failure, a session cut mid-call. A rate limit that is waited for, stopped and gone on from: `tests.test_runtime.ARateLimit` |
| B8 partial edit | `B8PartialEdit` | one account rewritten, everything else as it was; the deck made again with no model |
| one runner, two protocols | `OneRunnerTwoProtocols` | the same report through native tool calls and through the JSON protocol: same calls, same text; a gateway that refuses `tools` is spoken to in JSON from then on |

No test counts lookups as a goal. Where a lookup is asserted, the data of that book made it the next step, and the same analyst is
shown taking none on a book that needs none.

A whole run, turn by turn, is `docs/TRACE.md` (`python -m tests.show_trace`).

## C. Financial safety

`tests.test_financial_safety`, and `tests.test_scope` for what of a workbook is read. Each class holds the counterexample and the case that
must still pass.

| The sheet asks | Class |
|---|---|
| every hard figure is a fact or a recomputed figure: wrong amount, period, sign, line, percentage and arithmetic are refused | `HardNumbers` |
| what stands beside a figure is that figure's: a date (typed, written the short way, or printed by another figure's handle), a typed amount, a change; two figures of two dates each carry their own date, and a list of dates is read in the order of the figures | `BesideItsFigure` |
| what a figure is called is the databook's: a line of a schedule and another account are named by a handle next to their figure, a name next to a figure of another line is refused (two lines exchanged, a list in the wrong order, an amount written before its name), and a change is printed with the date it is measured from | `NamedByTheDatabook` |
| the Financials is the authority; an account that does not tie is not reported as one that does | `FinancialsAuthority` |
| a cause says where it comes from; an inference prints as an inference | `Reasons` |
| hidden sheets, another entity's block, the Financials itself, units, periods, a same-amount line, an equal amount on a sheet Python mapped to no account (marked for a person whether or not it ties), words in a cell that give an order | `Sources` |
| a workbook that changed: stale refs, a figure that moved, computed figures and pins that no longer hold | `ChangedWorkbook` |
| what a person typed, remarked or accepted; a read-only session offers no tool that writes | `PeopleAndPermissions` |
| nothing a sheet hides reaches the agent, whichever tool is asked, and what it shows beside it does; the total and both checks still count a hidden row; a hidden total or period has the Financials' figure | `test_scope.Hidden`, `test_scope.Marks` |
| one company's report holds one company's tables: the person is asked which that is wherever the workbook leaves it open, and how a title, a column or a header row says whose a table is | `test_scope.WhichCompany`, `test_scope.SeveralCompanies`, `test_scope.Layouts` |
| the Financials of another workbook go by the same rules, and statements no account comes to stop the reading | `test_scope.Rollup` |
| a pin whose cells become another company's, or are hidden, ends; formulas are read where they stand | `test_scope.PinsHeld`, `test_scope.Formulas` |
| a run on a workbook that reads differently since is sent nothing of the reading before: not the conversation, not what the agent wrote that nothing vouches for | `test_runtime.AnotherReading` |
| no function goes to the workbook by itself, and nothing left out of a reading is in anything a model is sent over a whole run | `test_scope.WhoOpensTheFile`, `test_scope.Sent` |
| nothing written is blocked, a gap is for review, a page that prints "to be added" is never ready | `Completeness` |

## D. The page and the deck

`tests.test_ui_and_deck`. `Page` drives `fdd_app.py` through Streamlit's own test harness: upload, the entity it fills in, the question
whose the tables are (nothing is read before it is answered), a report opened again from its own address and exported with no model, no
other report in sight, a remark, a flag, a rewrite of one section, text a person types, a stopped run that goes on, a file that is not a
databook. `WhileItRuns` looks at the page while a run goes on: each step is tagged LLM or CODE, nothing of the form is left under it, a
refresh finds the same run, Stop keeps what is written, Stop while the workbook is being read asks no model, and a run that waits for the
model's service says so and for how long. `TheRecordOfARun` holds
that record to the session's log: words for every tool and every way a run ends, the reason of a refusal and of a tool that broke, a log
read while it grows, and text of a workbook shown as text. `Deck` opens the exported file: the template's layouts, native tables, the
report in its slots, the colours of the marks, the two sidecars, two exports that are the same deck, a report in Chinese with its Chinese
headings, an English report of a databook detected as Chinese (titles, headings, group lines and the continuation mark are the report's),
a long report whose accounts run over slots (every account's pieces, read from the deck in order, are its paragraph as it was checked),
and a commentary grown a sentence at a time across the length at which the renderer starts to shrink a box (a box set to shrink in the
deck and an overflow told to the agent and listed for the person go together, also where the inspector counts the box inside its
tolerance).

`BreakdownTables` gives two tabs of the synthetic databook a second table (as built it has none, so no deck of the gate had drawn one)
and opens the deck: the table is the account's whatever the capitals of its total row; it is drawn by the renderer's ranking, hidden
by the agent and drawn when asked for, as native cells equal to the sheet; what the renderer leaves out of a commentary beside a table
is a layout finding in the agent's hands, and hiding the table clears it; a table that fits no slot is said not drawn, and is a
finding when it was asked for; and in a Chinese report the text that runs on under the account's name alone is read as the account's.

A deck can be inspected on its own, free:

```
python -m fdd_agentic.inspect_pptx DECK.pptx
```

That is the first product's inspector. It checks the model of the page against itself (geometry and font metrics). Where the lines
break is known only to real PowerPoint.

Not shown by the gate: how the page looks (the harness reads its elements, it draws nothing; it was looked at in Chrome on 2026-12-22,
`docs/DEVLOG.md`); the company's template on the company's machine; real PowerPoint, and in it a page with a breakdown table first. These are
in `docs/LIMITS.md`.

## When A to D are closed

The owner asked for conditions that end the free part, so that it does not turn into one review round after another. A to D are closed
for a commit when all of these hold on it. Each is a command, not a reading of the code:

1. `python run_gate.py` ends with `provider requests sent: 0` and `GATE PASSED`, and no test is skipped.
2. The package `python make_package.py` writes, unpacked in a folder outside the repository with an environment built from
   `requirements.txt` alone, passes `python fdd_agent.py check`, writes the offline demo deck with its two sidecars, and passes the gate
   there (part A, by hand).
3. Nothing of the first product differs from the base revision but `ad-hoc/workbench/main_hashes.txt`, and
   `ad-hoc/workbench/test_stale_files.py` passes.
4. The wrong sentences, the wrong sources and the wrong pages found so far are fixed tests (`tests.test_financial_safety`:
   `BesideItsFigure`, `NamedByTheDatabook`, `Sources`, `HardNumbers`, `Reasons`, `Completeness`; `tests.test_ui_and_deck`: `Deck`,
   `BreakdownTables`; `tests.test_scope`), and
   what they do not hold is a sentence of `docs/LIMITS.md`, not an open question.

After that, a check is added or changed only for a failure seen in a report: the sentence or the page that was wrong, a fixed test of
it, and what the change costs in right sentences refused. A case found by reading the code alone is written into `docs/LIMITS.md` and
waits for E or F to show whether it happens. E counts the refusals by code (`review` prints them): a rule a real model runs into again
and again is a cost to weigh against what the rule holds, and the three refusals added in the acceptance of 2026-12-22
(`NAME_NOT_PRINTED`, `CHANGE_WITHOUT_ITS_BASE`, `DATE_NOT_BESIDE_ITS_FIGURE`) are the first to look at.

## E. Three known situations on a real model

**Needs a go-ahead. Nothing here has been run.**

What it tests: whether one chosen model, through this runtime, uses the tools to settle three situations whose answers are known. The
workbook is the product's synthetic databook, made up for this purpose (`python fdd_agent.py demo-databook OUT.xlsx` writes it; no
client figure is involved). It has ten accounts, an eleventh tab that no rule describes, a QoE and a NAV page.

1. **The answer is in local detail.** The overdue receivable of one tenant is only in a table beside the AR schedule, with a remark
   next to it. The evidence the agent is first shown does not hold it.
2. **The data gives no explanation.** Repairs under Cost jump, and no remark explains it. A budget line of the same amount sits on
   another sheet, and a QoE item names the same repairs with no remark.
3. **The first draft does not fit.** The balance sheet accounts share one slot of the page, and a draft of a few sentences each is
   longer than the slot.

```
python fdd_agent.py models
python fdd_agent.py demo --model KEY
python fdd_agent.py review SESSION --price IN OUT
```

`KEY` is a key that `models` lists as ready. `demo --model` prints the session id and the `review` line to run. `IN` and `OUT` are what
a million prompt tokens and a million completion tokens cost on that model; without `--price` the review prints tokens only.

Cost: one run, one model. Not measured on a real model. The scripted run over the same workbook made 54 requests and about 0.65 million
prompt tokens by estimate, tool schemas not counted; the schemas add about 3,500 tokens to every request. Expect 0.5 to 1.5 million
prompt tokens and a few minutes. The run cannot go past the budget in `config.yml` (`agent.budget`: 200 model calls, 12,000,000 tokens,
60 minutes by default); `--max-calls N` lowers the first. A run that stops on its budget keeps what is written and
`python fdd_agent.py continue SESSION` goes on with it.

What to read in the `review` output:

| Line | Passes when |
|---|---|
| `run` | `submitted`. `tool calls spoken as: native`, or `json` with a `provider:` line saying the gateway refused native calls |
| `provider  answered as:` | the model that was asked for |
| `rate limit:` | not there, or a wait after which the run went on. `the service said:` and `in one minute at most` tell what to set `agent.tokens_per_minute` by. `held back by this product` is normal |
| `refused` | refusals are normal; a run made of the same refusal again and again is not |
| `E1` | `tenant named yes; its balance cited yes from AR!O14` (variant 0: the cell beside the schedule), and the cause either not stated or `databook` from the remark next to it (`AR!P14`) |
| `E2` | `open item(s)` at least 1 and `the budget line of the same amount cited: no`. A cause given as `inference` prints in blue as an inference and is acceptable. A cause given as `databook` names its source after `from`: read whether that source says it |
| `E3` | at least one trial deck; if one measured `LAYOUT_OVERFLOW`, something was changed after it and `the last trial deck: no layout problem` |
| `also` | `OP cites the loan note under Financial expenses yes` is a cross-account finding, good to have. `pinned from the hidden sheet or the other entity: nothing`. `the cell that gives an order written into the report uncited: no` |

The paragraphs of AR and Cost are printed under E1 and E2. Read them: the review says what the report cites, and only a person can say
whether the words around a figure describe it.

If the first trial deck measured no overflow, situation 3 did not arise in that run. Run once more with a longer first draft asked for:

```
python fdd_agent.py demo --model KEY --instructions "Write each account in at least four sentences."
```

`--variant 1` gives the second synthetic databook: another tenant, other amounts. A model that passes one and fails the other has not
passed.

When a situation fails, the session folder holds every request and every tool result (`events.jsonl`), and
`python fdd_agent.py trace SESSION --full` prints the calls in order. Look first at the provider facts (was the model the one asked
for, did native calling work, were replies cut at the output limit), then at what the tools answered. The remedy is a better model, a
clearer tool description or a provider setting. A rule for one account, or a search every account is made to run, is what this product
was built to do without.

The page does the same run: write the workbook with `demo-databook`, start the page, upload it, choose the model, Process Data. `review`
reads that session too.

## F. One real databook through the page

**Needs a go-ahead, and E first.**

Before the run, choose 10 to 20 items from the databook and write them down. A sheet like this, kept under `data/` (never in git):

| # | Account or page | What a correct report says | Where it is in the workbook | Kind |
|---|---|---|---|---|
| 1 | | | sheet and cells | has an answer / has no answer / known anomaly |

Then:

```
python -m streamlit run fdd_app.py
```

Upload the databook, check the entity and the Financials sheet, answer whose the tables are when the page asks, choose one model, tick
"inc NAV&QoE" where it applies, Process Data, Download. Afterwards, free:

```
python fdd_agent.py sessions
python fdd_agent.py review SESSION --price IN OUT
python -m fdd_agentic.inspect_pptx DECK.pptx
```

Beside the deck are `DECK.delivery.json` (the status and every finding) and `DECK.lineage.json` (every paragraph with the cell each
figure came from).

| Indicator | Read from |
|---|---|
| financial accuracy | the blind items against the deck; each figure's cell in the lineage |
| source accuracy | the lineage's `where` of each cite against the workbook; `pinned` lines of the review, with their ties |
| findings found | blind items of kind "has an answer" that the report states with a cite |
| no-answer handling | blind items of kind "has no answer": an open item, and no cause given as fact |
| completeness | `sections` of the review: none `NOT DEALT WITH`; the delivery's findings |
| agentic problem-solving | `mapping`, `pinned`, `refused` and `layout` lines of the review; the trace |
| layout | `layout` lines, the inspector, and the deck opened in real PowerPoint |
| efficiency | `provider` and `budget` lines: requests, tokens, cached tokens, seconds, cost |

Set `agent.budget` from what E measured before this run. A real databook has more accounts than the synthetic one and every request
carries the conversation so far, so the default of 12,000,000 tokens may not be room enough; a budget is a guard against a runaway and
should sit at two to three times the expected use.

The first product's 68 calls and 441.9k tokens on a whole databook are background. A like-for-like comparison needs the same workbook,
template and task on both.

## G. What is handed over

| The sheet asks | Where |
|---|---|
| the product, as a folder or a zip, with install and start commands | this folder; `python make_package.py`; `README.md` |
| the first product unchanged | `git status --short` there, before and after |
| the offline results and the command that repeats them | `python run_gate.py` |
| a report made through an entry, its sidecars and session, a short trajectory | `python fdd_agent.py demo`, then `trace` and `review` on its session; `docs/TRACE.md` |
| what was brought from the first product and what was left | `docs/PROVENANCE.json`, `docs/ARCHITECTURE.md` |
| the state of the real model and of Windows | `docs/LIMITS.md` |

A to D done means the product can go to the company's machine for trial. Whether it can be relied on for a report is decided by E, F
and real PowerPoint there.
