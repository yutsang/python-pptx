# What is not verified, and what this product does not do

Everything in `docs/ACCEPTANCE.md` parts A to D was shown on one machine, offline. This page is the rest: what that cannot show, what was
measured only as an estimate, and what the design leaves to a person.

## Not verified

### A real model

On 2026-12-23 three reports on a real databook were finished by a real model on the company's machine: 22 of 22 sections, handed over by the model.
Four runs before them were stopped by something this product did not handle (`docs/DEVLOG.md`). Nobody has yet compared what they say with
the databook and the project team's own report. In every other run a scripted stand-in had the model's place. Still unknown
(`docs/ACCEPTANCE.md`, part E):

- whether the JSON protocol works on a real gateway: the adapter changes to it once when the `tools` parameter is refused, and that path is
  tested against a fake gateway only;
- whether a run on the gateway stays clear of its limit now. The 429 of 2026-12-22 came when the last minute held 1,162,637 tokens and the next
  request was about 70,000; the provider allows 1,200,000 a minute for that model. The runs of one process hold themselves to 800,000 together and
  wait out a refusal, but other processes and other people count against the same limit, and the gateway may have one of its own;
- whether every machine that runs reports trusts the gateway's certificate. It is checked since 2026-12-25, and a network that puts a certificate of its own in
  between needs that one on the machine or named as `ca_file`; a run says so at its first request and costs nothing;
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

These leave out the tool schemas, about 3,500 tokens on every request, and a stand-in's replies are shorter than a model's. The estimate is
also low by about a quarter where there are many figures. Counted with the tokenizer of the model in use (2026-12-23), a run that first reads
every account and forty ranges and then writes each section once took 50 to 62 requests and 2.1 to 3.9 million tokens on four real databooks,
its largest request 57,000 to 87,000.

Measured on a real model once (2026-12-23, a databook of 22 sections, from the page): 103 requests, 8.3 million tokens of which 8.0 million were
cached, 80,000 a request on average, about 12 minutes with 6 of them spent waiting to stay under the tokens a minute.

Every request carries the conversation so far, so tokens grow faster than calls. The conversation is cut back when it passes
`agent.context_tokens` (120,000 by default): older tool results leave the model's view and what they showed stays citable. A model that
investigates will make more requests than the plain runs above, each nearer that limit. On a real databook the default budget of
12,000,000 tokens is half as much again as that run; a model that goes back often may use it up (another took 11.5 million). A run that stops on its budget keeps what is written and can be
continued, and `agent.budget` in `config.yml` sets the room.

What lowers the cost, none of it tried on a real model: a provider that caches a repeated prompt prefix (the conversation only grows
between two cut-backs, and `review` prints the cached tokens the provider reports); a smaller `agent.context_tokens`; a model that makes
several calls in one turn.

The product holds no price list. `python -m fdd_utils review SESSION --price IN OUT` multiplies.

### The company's machine

- **Windows.** `check` passed there, the page runs there, and three whole reports were written there (Python 3.13.16, Streamlit 1.68.0, pandas 3.0.5).
  That was from `fdd_agentic_v2/`. From `fdd_utils/`, since 2026-12-23, `check` passed there, a saved report was exported there and the page started; no
  report has been written from it there yet.
- **Python.** The gate passed on 3.13 and on 3.9, each in a new environment made from `fdd_utils/requirements.txt` alone (`README.md`,
  "Verified on"). On 3.9 the two page tests that upload a file are skipped: the Streamlit pip installs there has a test harness that
  cannot upload. Its lower bounds were not tried one by one.
- **The company's template.** The four real databooks and the synthetic one were drawn on this machine's copy of the template with no
  layout problem by the product's own measure. The copy on the company's machine may differ.
- **Real PowerPoint.** The trial deck and the inspector measure with font metrics. Where the lines break is known only to PowerPoint. A
  clean measure here is not a clean page there: the first deck looked at in it (2026-12-23) had nine faults the measure had not shown. Exported again and looked at
  again the same day it had six more, of the wording and of one heading (`DEVLOG.md`). They are fixed and not yet looked at there. One place to look first: the date columns of a breakdown table are exactly as wide as
  the measured header (`2022-12-31`, `2022年12月31日`). Drawn with LibreOffice in the acceptance of 2026-12-22, the header broke in two,
  the table grew by a line and its source line touched the table. LibreOffice is not PowerPoint, so this is a question and not a finding.
- **How the page looks.** Light for everybody since 2026-12-23. Looked at in Chrome on the development Mac, on Streamlit 1.68, 1.52 and 1.50, with a browser set to dark,
  one that darkens every page by itself, and one in which "Dark" had been chosen before; every text was measured against what is behind it. 1.68 is light in all of
  them. 1.52 and 1.50 still show the dark look, with light text, to a person who once chose it in the menu. Not looked at in the company's browser.
- **Stop waits for the call in flight.** With a model that takes a minute to answer, the run ends when that answer has come. While the run
  waits for a rate limit, Stop is at once.

### A server

Tried on the development Mac only, from a clean folder made as `README.md` says: two people at once in two browsers, four reports at once in one
process (each deck the same as when written alone), the usage and the logs taken from the page. No server of the owner's has been seen.

- **There is no login.** Whoever reaches the address of the server can upload a databook and spend tokens. A report is found only by its own address, which
  holds a random key: whoever is given that address sees the report.
- **`data/` is never emptied by itself.** Every upload, session and deck stays, with client figures in it. Old folders in `data/sessions`, `data/uploads` and
  `data/output` can be deleted by hand while nothing runs; a report whose session is gone cannot be opened again.
- **All the reports of one server share the tokens a minute** (`agent.tokens_per_minute`): two at once each take about as long as both one after the other
  when the limit is what holds them. The limit of the provider is the account's, so another machine on the same key takes from it too.
- **Stopping the server stops what is running.** What was written stays, and Continue goes on from there.
- **Usage counts the runs of the page and of the command line**, by report. What a provider bills is not known here.

### Real databooks

Four real databooks were read and written up by the stand-in on this machine, each to a deck. None of them has a QoE or NAV tab the
reader locates, so the bridge pages have run on the synthetic databook only.

`dev/sweep_books.py FOLDER` runs every tool that reads over every visible sheet of the databooks in a folder, once for each answer to whose
the tables are, and looks through what came back for texts and figures that stand only in cells left out of that reading. On the five here
(2026-12-22) no tool broke, and of the 312 texts and figures left out of the databook of three companies none was handed over. It says
nothing about a shape none of them has.

One of the four showed a fault that came over with the renderer: an account with 29 non-zero component facts was left out of the deck by
the renderer's own test of "no period carries a balance". That test no longer decides for an account the agent wrote
(`pptx/payloads.py`, `keep_without_balance`). The reading of that tab is still the first product's: what its reader misreads, this
product misreads, and the agent sees the misreading as its evidence.

## What is read of a workbook, and what is not

One module decides this for a workbook and the company the report is on (`workbook/scope.py`), and every reader works from its answer: the
sheet map, the search, the label beside a figure, the notes, the supporting tables, a pin and the same pin read again (`tests.test_scope`).

### What a sheet hides

- **Nothing that stands on a hidden sheet, row or column is handed to the agent**: no title, label, note, remark, figure or ref. A read
  says that something was left out and where. Hidden is what the file marks as hidden or gives no height or width. A narrow column and
  text in a white font are not. A merged cell is hidden when its first row or column is.
- **A hidden row of an account's schedule counts in the checks and is no line.** The total Excel wrote has it in, so Python keeps it in
  the total, the tie to the Financials and the check of the lines, and the account says that the row is there. When the hidden row is the
  total itself, the total given is the Financials' figure. A breakdown table is drawn only when the lines shown add up to the total.
- **A hidden column of a schedule is not read.** Its period has the Financials' total and no lines, and the account says so. A period the
  Financials do not have (the months folded under a year) is left out without a word. With the adjusted columns hidden and the audited
  ones shown, the audited figures are read and held against the Financials.
- **A schedule whose label column is hidden, or every column of figures, is not read as an account.** The delivery says that its line of
  the Financials has no schedule tab.
- **What a column is** (its stage, its date) is read from the header rows even when they are hidden. Only that is said of it: "Indicative
  adjusted", 2024-09-30.
- **The lines of the Financials sheet are read whole.** Its hidden lines are in the deck's statement tables and in the totals the accounts are
  held to, and the delivery says so (`STATEMENTS_HIDE_CELLS`). The agent is not given their names.
- **A period whose column the Financials sheet hides is not in the report**, and the delivery names it. A tab that shows that period is still
  read for it, with nothing to hold it to. With every column of the adjusted figures hidden they are read as they stand.
- **A balance sheet that does not balance is printed as it is.** The delivery names the period and the two totals (`DOES_NOT_BALANCE`).
- **On the QoE and NAV pages a hidden row that a total adds is drawn**, because the total printed under it would not add up. It is no item,
  has no reason beside it and is not in the opening lines, and the delivery says so (`BRIDGE_HIDDEN_ROWS`). The page's fixed sentence on
  a tax exposure names no tax when the sheet hides one of the lines it is made of.
- **A table beside a schedule with several hidden rows together** is read in parts: two blank rows part two tables.
- **A workbook whose hidden rows and columns cannot be told is not read** (an `.xls`, a file that opens as no zip). The page says to save
  it again as `.xlsx`.

### Whose a table is

- **The names of a workbook are the ones its schedules are titled with.** Read as a title: "subject - NAME" or "NAME - subject", the
  dash (a hyphen or an en dash) with a space on each side, over the figures of a table and alone on its row but for a unit, a date or a
  link that has its column to itself. A name that stands over tables of two subjects or more is known from then on, and is read where it
  stands alone or as one part of three. A date in the title ("subject - NAME as at 30 September 2024", "subject - 30 September 2024 -
  NAME") is taken off first, and what is left is the name. A title with the name in brackets, after a colon or an em dash, or after a dash with no spaces is
  not read: such a sheet tells nothing apart, and is read as this report's.
- **A title is over a table that begins at most three rows below it (any number, for a name the workbook uses elsewhere) and two columns to its side.** One that stands further off is over none, and the
  untitled tables below it are read as this report's. Where such a title names another company, the page and the delivery say which cell it is
  (`TITLE_OVER_NO_TABLE`), and a person looks.
- **A person says which of these names are the report's.** Python settles it alone in three cases: the tables name nobody; the name typed
  is written on them, in either of its languages, with its legal form or without; or the name typed is a part of one of them, or only one
  is found, and that one is on more than half of the schedules or on the Financials. Otherwise the page asks before anything is read
  (`--own NAME` on the command line, once for each name), and says which name the Financials or the number of tables point to. Nothing is
  chosen for the person.
- **What stands after the dash is taken for a name** unless it is an account, a statement, a date or a period, "by ..." or words in small
  letters. A bank, a phase or an ageing is asked about like a company, and its table is left out unless the person chooses it. When a name
  that was not chosen stands on tables that come to the report's own Financials, the delivery is for review and says which
  (`LEFT_OUT_HOLDS_ITS_FIGURES`). It is not taken back by itself, because an equal total does not say whose a table is.
- **A second name in the headings of the company's own tables** (its group's, or "Alder Group - Databook" on every tab) is asked about too.
  Not chosen, those tables are left out, and a run with no schedule left to read stops and says so.
- **The other companies' cells are not read, found or pinned.** A read says whose they are.
- **One table can hold several companies**, told apart by a column or a row of headers that names them. That counts when the header says
  they are companies ("Company", "公司名称"), or when every one of them is a name the workbook titles tables with. A table of companies
  that no title of the workbook uses and no person names is read: nothing in the workbook says that they are not the report's.
- **A sister company as a counterparty is still a sister company.** In a table of this company's customers the row of a company whose tables
  the workbook also holds is left out with them.
- **A company's name misspelt**, or written in a second language the workbook nowhere puts beside the first, is a second name in the
  question: choose both.
- **A table headed by a sister company's bare name is hers**, also when it lists this company's balance with her.
- **The first table of a tab is the account's.** A small table without a title that stands over it is read in its place.
- **One name on the Financials sheet alone is not asked about**: it is as often the project's. Two or more are, when one of them titles a
  schedule too or no schedule is titled.
- **The Financials of another workbook go by the same rules**: whose statements they are, and which of their rows are hidden. A Financials
  sheet, in this workbook or another, that not one schedule comes to in any period stops the reading: it is another company's, or another
  version.

### When the workbook reads differently

- **The conversation belongs to one reading.** A file saved again, a row hidden since, another answer to whose the tables are, or an update
  of the product makes it another reading: the agent begins a new conversation, and what it wrote that nothing vouches for (an open item,
  a reason to leave a section, a label, a paragraph whose refs no longer hold or that has none) is kept out of its sight and stays in the
  report for a person.
- **A file saved while a run goes on is read again before the next request.** The run begins a new conversation on it. When it cannot be
  read (half saved, moved, or its tables now carry another name) the run stops and says so. Better is to leave the file alone meanwhile;
  the page works on its own copy of what was uploaded.
- **A pin made before 2026-12-25 does not know what its row and its column were called.** Every pin is made again from the workbook as it reads now, and is
  gone when its cells, its period, its unit, what it ties to, or the names of its row and column come out otherwise. For an older one the last two
  cannot be compared: they were not kept.
- **A sentence that repeats a text hidden since in the agent's own words, and cites figures that still hold, stays.** Python does not know
  where the words came from. After hiding a remark, read the paragraphs of its account.

### Comments, pictures and formulas

- **A picture or a chart on a sheet is not read, and no tool says that one is there.** A figure or a remark that stands only in a picture
  has to be typed into a cell.
- **A cell's comment (the yellow note of Excel) is not read.** A remark that is to count is written in an ordinary visible cell: right
  of the figures on the account's tab it becomes a note of the account, elsewhere it is found by search and can be pinned.
- **Formulas are shown, not followed.** `read_cells` with `formulas: true` prints a cell's formula; the agent reads where it points.
  Search does not look inside formulas. A workbook saved by a program that does not calculate has formulas with no stored value: those
  cells are named, and they hold no amount.
- **In a table beside a schedule a whole number of four digits is taken for a year.** A table in whole thousands (1500, 4720) loses those
  rows as facts, and all of its rows when the first is one of them. The cells can still be read and pinned. That reading is the first
  product's; on the five databooks here it costs nothing.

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
- **A bridge that stands to the right of column L** is not read. A tab that looks like one is named in the delivery with what it lacks
  (`BRIDGE_NOT_CONFIRMED`).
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
