# What is not verified, and what this product does not do

Everything in `docs/ACCEPTANCE.md` parts A to D was shown on one machine, offline. This page is the rest: what that cannot show, what was
measured only as an estimate, and what the design leaves to a person.

## Not verified

### A real model

Two runs were started on a real model, both by the owner from the page on the company's machine on 2026-12-22. Neither wrote a report:
each was stopped by a fault of this product (`docs/DEVLOG.md`). They show that the gateway answers and that the model calls the tools. In
every other run a scripted stand-in had the model's place. Unknown until a run is finished (`docs/ACCEPTANCE.md`, part E):

- whether the chosen model, through the company's gateway, takes native tool calls. If the gateway refuses the `tools` parameter the
  adapter changes to the JSON protocol once and says so in the run record; that path is tested against a fake gateway only;
- whether the gateway accepts `temperature: 0.1` and `max_tokens: 8000` (`agent.model_settings`), and whether a model that returns
  `reasoning_content` needs it sent back, which the adapter does;
- how well a model decides: what it looks into, when it stops, how it writes. The scripted analysts show what the runtime does with
  decisions. They say nothing about a model's.

### What a run costs

Measured as estimates only, with the stand-in:

| Run | Requests | Tokens (estimate) |
|---|---|---|
| the synthetic databook, plain writing | 31 | about 0.20 million |
| the synthetic databook, with lookups, a mapping, a second pass on two accounts and three trial decks | 54 | about 0.65 million |
| four real databooks of 9 to 24 accounts, plain writing with no lookup | 24 to 54 | 0.16 to 1.02 million each |

These leave out the tool schemas, about 3,500 tokens on every request, and a stand-in's replies are shorter than a model's.

Every request carries the conversation so far, so tokens grow faster than calls. The conversation is cut back when it passes
`agent.context_tokens` (60,000 by default): older tool results leave the model's view and what they showed stays citable. A model that
investigates will make more requests than the plain runs above, each nearer that limit. On a real databook the default budget of
4,000,000 tokens may run out before the report is handed over. A run that stops on its budget keeps what is written and can be
continued, and `agent.budget` in `config.yml` sets the room.

What lowers the cost, none of it tried on a real model: a provider that caches a repeated prompt prefix (the conversation only grows
between two cut-backs, and `review` prints the cached tokens the provider reports); a smaller `agent.context_tokens`; a model that makes
several calls in one turn.

The product holds no price list. `python fdd_agent.py review SESSION --price IN OUT` multiplies.

### The company's machine

- **Windows.** `check` passed there and the page runs there (Python 3.13.16, Streamlit 1.68.0, pandas 3.0.5). No whole report has been
  written there yet, and `start_app.bat` was not tried.
- **Python.** The gate passed on 3.13 and on 3.9, each in a new environment made from `requirements.txt` alone (`README.md`,
  "Verified on"). On 3.9 the two page tests that upload a file are skipped: the Streamlit pip installs there has a test harness that
  cannot upload. `requirements.txt` carries the first product's lower bounds; they were not tried one by one.
- **The company's template.** The four real databooks and the synthetic one were drawn on this machine's copy of the template with no
  layout problem by the product's own measure. The copy on the company's machine may differ.
- **Real PowerPoint.** The trial deck and the inspector measure with font metrics. Where the lines break is known only to PowerPoint. A
  clean measure here is not a clean page there. One place to look first: the date columns of a breakdown table are exactly as wide as
  the measured header (`2022-12-31`, `2022年12月31日`). Drawn with LibreOffice in the acceptance of 2026-12-22, the header broke in two,
  the table grew by a line and its source line touched the table. LibreOffice is not PowerPoint, so this is a question and not a finding.
- **How the page looks.** Looked at in Chrome on the development Mac, on Streamlit 1.68 in light and dark and on 1.50 in light, at
  1280x720, 1536x864 and 1920x1040, with the scripted analyst at work. Not looked at in the company's browser. Streamlit before 1.51 does
  not know the two palettes of `.streamlit/config.toml` and uses its own around this product's.
- **Stop waits for the call in flight.** With a model that takes a minute to answer, the run ends when that answer has come.

### Real databooks

Four real databooks were read and written up by the stand-in on this machine, each to a deck. None of them has a QoE or NAV tab the
reader locates, so the bridge pages have run on the synthetic databook only.

`dev/sweep_books.py FOLDER` runs every tool that reads over every visible sheet of the databooks in a folder. On these four no tool broke
(2026-12-22). It says nothing about a shape none of them has.

One of the four showed a fault that came over with the renderer: an account with 29 non-zero component facts was left out of the deck by
the renderer's own test of "no period carries a balance". That test no longer decides for an account the agent wrote
(`pptx/payloads.py`, `keep_without_balance`). The reading of that tab is still the first product's: what its reader misreads, this
product misreads, and the agent sees the misreading as its evidence.

## What is read of a workbook, and what is not

- **A hidden sheet, a hidden row, a hidden column** are not read, found or pinned by the agent through `read_cells`, `search_workbook`
  and `pin_evidence`. A read says that something was left out and where. **This is not yet true of everything the agent is handed**: a
  second review (2026-12-22, recorded in `docs/DEVLOG.md`, not fixed yet) reports hidden text in the sheet map's titles, in the row label
  given with a visible figure, in an account's notes by a fallback of the notes reader, and in the reasons of the QoE and NAV items.
- **Another entity's cells are refused as a pin, and labelled in a read and a search.** Of the ways round this that the same review
  reported, three are closed (2026-12-22, `tests.test_financial_safety.Scope`): a tab titled for a sister company is no longer read as an
  account of this one, whether Python or `propose_mapping` asks for it; a cell that only reads like a title starts nothing; tables side by
  side are each their own title's. Two are open: companies told apart by a column of one table are not told apart here, and a pin made
  before the workbook changed is not asked again whose it is. A run on a workbook that holds more than one entity, or hidden rows, is to
  be read with that in mind.
- **A hidden row inside an account's own schedule is still one of its lines.** Python's extraction of a schedule is unchanged, so its
  total is the workbook's (Excel's total counts a hidden row) and the row is offered with its figure. Only the free text of a hidden
  row or column (a remark, a detail column) is kept back.
- **A column narrowed to nothing, or text in a white font, is not hidden** as far as this goes: what is read is the row's and the
  column's `hidden` mark in the file.
- **The old binary format (`.xls`) says nothing about hidden rows and columns here**, and neither does a file this cannot open as a
  zip: such a workbook is read as if it hid none.
- **A cell's comment (the yellow note of Excel) is not read.** A remark that is to count is written in an ordinary visible cell: right
  of the figures on the account's tab it becomes a note of the account, elsewhere it is found by search and can be pinned.
- **Formulas are shown, not followed.** `read_cells` with `formulas: true` prints a cell's formula; the agent reads where it points.
  Search does not look inside formulas. A workbook saved by a program that does not calculate has formulas with no stored value: those
  cells are named, and they hold no amount.
- **Whose table a cell is in is read from the titles on the sheet**: a line "subject - NAME" over the figures of a table, with nothing
  else on its row but a unit or a date. A sheet with no such titles tells nothing apart, and a figure of another entity on it is not known
  as one. What follows the dash is taken for a company unless it is a date, a period or a unit, so a table titled "Rent income - accrual
  basis" reads as another entity's when the chosen entity is one the titles use. One of the databooks here has one such title: 18 rows of
  one tab are labelled, with the name that was read, and cannot be pinned.
- **A name typed for the entity that the workbook does not use** ("Project X") tells no table from another. The first table of each tab
  is then read, and the page says so beside the box.

## What Python does not check

Python holds every figure: a number in a paragraph is a fact, a computed figure or a pinned cell, printed by Python, in the period and
the direction the evidence has. It also holds where things stand: a date, a typed amount and a change belong to the figures of their own
sentence, and in a sentence with figures of more than one date each date stands next to its own figure
(`tests.test_financial_safety.BesideItsFigure`). A line of a schedule, and any account other than the section's own, is called by the
name the databook gives it, printed by Python next to its figure (`{{F5|name}}`), and a change is printed with the date it is measured
from (`tests.test_financial_safety.NamedByTheDatabook`). It never reads the words between them. What that leaves:

- **That a cited text supports the cause stated.** A paragraph that gives a cause says where it is from (`databook`, with the note or
  the pinned text; `inference`, printed as one). Python checks that the source exists and is words from the workbook. Whether those
  words mean what the sentence says is read by a person.
- **What the section's own total is called.** The page's heading names the account, so its total and the change of its total are
  printed without a name handle. A sentence can still type another name beside them ("Third-party receivables were" before the
  account's total). The same holds for a figure Python has no name for: a share, a sum, a difference, a pinned cell are described in
  the agent's words. The lineage beside the deck gives the line and the cell of every figure so that a reader can check.
- **Names read as the databook writes them.** `{{F5|name}}` prints the row's label as it is in the workbook, in the workbook's
  language and capitals ("其中472.0万元为Third-party receivables" in a Chinese report on an English databook). The agent may add its
  own wording beside it; it may not replace it.
- **A sentence that goes on about a line without naming it** ("It was CNY3.48 million a year earlier.") is refused although it may be
  right: Python cannot know what "it" is. The line is named again, or both figures stand in one sentence under one name.
- **What a pinned cell is.** Python reads a pinned cell's amount, its unit and its period, and whether it equals the figure it is tied
  to. An equal amount of the same period is not the same item. A figure pinned from a sheet Python mapped to no account is therefore
  always marked for a person (`FROM_ANOTHER_SHEET`, with the first label of its row as the workbook writes it), whether or not it ties,
  and a report that cites one is for review until a person has accepted the sentence. A cell pinned on the account's own tab is not
  marked: it is on the sheet Python mapped to that account, and what the sentence calls it is words, as in the point above.
- **Which of a change's two dates is which.** A sentence that prints a change shows the date it is measured from (`{{D2|base}}`, or
  the figure of that date); one that shows only the later date is refused. With both dates in the sentence, which one the words call
  the starting point is words: "from 30 September 2024 to 31 December 2023" for a change that runs the other way is not caught. A
  change stated without its starting point ("rose by 1.8% in FY23") is refused although it may be right.
- **A sentence that prints one date for two figures of different dates** is refused although it may be right ("X as at D, against Y a
  year earlier"): Python cannot tell it from the same sentence with X and Y exchanged. The refusal says how to write it (each figure with
  its own date, or no date).
- **A statement with no figure in it.** "The balance was collected in full" prints no handle and no amount, so nothing holds it.

## Known behaviour

- **A page can stay a few lines over.** The packer folds a nearly empty last slot back into the one before it, which can leave a slot at
  about 110% instead of opening a continuation page. The trial deck reports it as `LAYOUT_OVERFLOW` with the accounts in the slot and
  what each holds, and the agent shortens. The packing rules are the first product's and were left alone.
- **A slot left over its room is set to shrink.** Up to two lines over (the renderer's tail tolerance, by its own count) a box keeps
  its font and its last lines stand out below it. Past that the renderer writes PowerPoint's shrink-to-fit on the box, asking for no
  less than 70% of the font size. PowerPoint then prints the size it chooses: the renderer's own notes record a real deck where 99% was
  asked and about 87% was printed, a column of smaller text with blank space under it. That rule is the first product's and was left
  alone. What this product holds is that it is never silent: every box set to shrink is a `LAYOUT_OVERFLOW` of the trial deck, with
  what was asked of PowerPoint, and of the delivery list. That includes a box the inspector counts inside the tolerance (its count and
  the renderer's differ by a fraction of a line; until the acceptance of 2026-12-22 a box 1.8 lines over by the inspector's count was
  set to 93% and nothing said so). The agent is refused at `submit_report` until it shortens the text or says it leaves it.
- **An account that runs over two slots is cut where the slot ends**, which can be inside a sentence ("...The balance stood at" on one
  page, "CNY38.02 million..." under the account's name and `(cont'd)` on the next). Nothing is dropped and nothing is added: a test reads
  the pieces back in order and compares them with the paragraph. Where the cut falls is the first product's packing, left alone.
- **Names of lines stay in the databook's language.** A Chinese report of an English-labelled databook prints the account headings and
  the statement in Chinese (from `mappings.yml`), and the lines of a schedule as the schedule writes them.
- **A bridge column headed by a date** prints the date as `2024-09-30` on the QoE and NAV pages.
- **The inspector's `PARTIAL row` warnings** on the QoE and NAV tables are its reading of the tables' spacer column.
- **One databook per run on the page.** The first product's batch of several files is not here. A roll-up workbook that holds the
  Financials can be given beside the databook.
- **One model writes a report.** There are no roles and no second model. The page offers the models of the `workbench`, `dashscope`
  and `local` blocks of `config.yml`, as the first product's page does. A filled-in `deepseek` or `openai` block is reached by name
  from the command line only (`--model deepseek`); it is never the default.
- **The synthetic databook has no account with a breakdown table.** The tests of one (`BreakdownTables`) give two of its tabs a second
  table and open the deck. The real databooks have them (1 to 10 accounts each) and their decks drew them.
- **Beside a breakdown table it draws, the renderer keeps a capped commentary**: one text above the table and one below, about 340 and
  700 characters in English and 220 and 450 in Chinese (less above when the text ends with "set out below"). What is over is on no
  slide. The caps are the first product's and were left alone. The trial deck says how much is missing and where it starts
  (`LAYOUT_TEXT_NOT_AS_CHECKED`), and the agent shortens or hides the table; `submit_report` is refused until then, as for an overflow.
- **A table that fits no slot with its commentary is left out by the packer**, and the commentary is printed whole. The trial deck says
  `not drawn` with the reason; it is a finding only when the agent had asked for the table.
- **Which tables are drawn when the agent says nothing is the first product's ranking**: tiers of accounts by name and a cap of three
  per deck (`pptx/helpers.py`). It is the one place where the code holds a preference by account. `table: show` and `hide` override it.
- **What the read-back compares** is the letters and digits of the checked text against the commentary boxes. It does not look for
  text the slides hold and the report does not, and it does not count punctuation or spaces (the renderer drops a full stop that would
  stand alone, and moves spaces where it cuts).
- **Whether an account's paragraph is Chinese is guessed from its text** by the renderer (three characters in ten). A Chinese
  paragraph full of English line names is taken for English: it gets the English caps beside a table, and a closing "明细如下：" is
  not taken out when no table is drawn, so the phrase can point at nothing. Seen on the synthetic databook in Chinese; no slot was
  mis-measured by it in the decks looked at. Left alone.
- **The offline analyst is a stand-in.** It writes the plainest paragraph the evidence supports and looks nowhere. Its deck is
  marked `OFFLINE_DEMO_MODEL` and is never `ready`.

## Private data

`data/` holds client figures: uploaded workbooks, sessions, decks and their sidecars, logs. `events.jsonl` in a session folder has every
tool result in full. None of it is in git or in the package, and `make_package.py` stops when a private file is among what it was told
to pack. A session folder is not something to send to anyone who should not see the databook.

Opening a session for reading adds a line to its log (`session_opened`) and changes nothing else.

Comments copied from the first product quote figures and row labels from real runs. On 2026-12-21 the text of the workbooks on the
development machine, and the names known there, were matched against every file an `add` of this folder would take, and none of
those names is in it. That scan knows only those workbooks. Before a commit, the guard that matters is the maintainer's own list of
names.
