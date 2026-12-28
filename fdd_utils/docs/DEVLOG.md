# Development log

Where the work stands, what was decided and why, and what was tried and taken back. Read this first when picking the work up. Entries
about something that was tried and dropped stay here: the record is what stops the same attempt being made twice.

## State on 2026-12-23

This is `fdd_utils/` since 2026-12-23 (the next section). Built from the first product at commit `94c7f03`, in a folder of its own, `fdd_agentic_v2/`, and on
`main` since 2026-12-21. No request to a model provider has
been made from the development machine: those are the owner's, on the company's machine.

| Phase of the plan | State |
|---|---|
| 0 scaffold, copied layers, own paths, provenance | done |
| 1 provider adapter, registry, session, loop | done, under test |
| 2 report state, evidence ledger, handles, checks, delivery | done, under test |
| 3 workbook tools, template and layout tools, trial deck | done, under test |
| 4 page, command line, gate, package, documents, clean-folder run | done; the page drawn anew after the second run |
| what is read of a workbook | one judgement for every reader, and a person says whose the tables are wherever the workbook leaves it open; the findings of three scope reviews are fixed, the last ones wait for the reviewer to read them again |
| Windows, a real model | three whole reports on a real databook; the deck of the third looked at in PowerPoint twice, nine faults and then six fixed, the last six not yet looked at there |
| a server | the steps are in `README.md`, tried on the development Mac; not yet on the owner's server |
| acceptance E, F | not done |

To check the state, free:

```
python run_gate.py
python -m fdd_utils demo
```

## It takes the place of the first product, 2026-12-23

The owner: the product is the folder `fdd_utils/` and `fdd_app.py`, and the first product goes into a zip on their machine. In the sections below the old names
stand as they were: `fdd_agentic_v2/fdd_agentic/` is `fdd_utils/`, `python fdd_agent.py X` is `python -m fdd_utils X`.

- **Everything of a machine is in the folder.** `config.yml`, `template.pptx` and `data/` stand in `fdd_utils/`, the first two where the first product had them. So
  a copy of the package laid over it finds its settings, and what else that product left (`logs/`, `output/`, `config.json`, its modules) is no part of
  the fingerprint; `check` names the modules.
- **A saved report names its workbook by the whole path,** and that path moved with `data/`. A workbook that is not where the report says is looked for by its name
  in the product's own `uploads/`, where the name holds the hash of the content, and `output/`, where `demo` puts its own.
- **`.streamlit/config.toml` became `ui/settings.py`.** A dot-folder beside the app is what a person who copies "the folder and the app" leaves behind. The page
  puts the settings in place when it is first drawn and draws itself once more, because the theme is sent as a run begins. The watcher of source files is
  chosen by the server before that, so it is replaced where it is looked up.
- **The list of files is `fdd_utils/files.json`.** The package's old manifest stood outside the folder.
- **The record of what was copied stopped here.** With the first product gone there is nothing to keep in step with (`ARCHITECTURE.md`).
- **The first product's tests.** Seven of them held layers that are still here and run in the gate. The rest tested what is gone.
- **Not done: a subcommand for the inspector.** `python -m fdd_utils.inspect_pptx` runs as it did. A file of the package started by its path does not: the folder of
  a script comes first on the import path, and `fdd_utils/pptx` then hides python-pptx.

## Acceptance A to D, 2026-12-22

The owner's acceptance plan was run against commit `874462c` by a reviewer who did not write the code, offline, with no request to a
provider. A (a clean folder outside the repository, a fresh environment, the package, the gate) passed as built. C did not: the
sentences of the three review rounds were written through `write_section`, and every printed piece of a sentence could be true while
the sentence was false. Of 49 sentences, 18 that were wrong were written with no mark, and a ledger row of the same amount was written
as the source of a provision. What was changed, each with fixed tests and each in a commit of its own so that it can be dropped:

| Change | What was written with no mark before | Tests |
|---|---|---|
| a date, a typed amount and a change belong to the figures they stand beside | the latest balance under the date another handle prints; a bare year or `FY23` beside a figure of another year; two balances under each other's dates; an amount typed in a sentence that prints no figure of it; last year's change between this year's balances | `BesideItsFigure` |
| a figure pinned from a sheet Python mapped to no account is marked for a person, tie or no tie | "Office electricity", equal to the provision in every period, written as the impairment charge recorded in the ledger | `Sources` |
| a line and another account are named by a handle (`{{F5|name}}`), and a change is printed with the date it is measured from (`{{D2|base}}`) | the gross receivables under the provision's name; two lines exchanged; an amount written before the wrong name; another account's total under this account's name; a rise "since" the balance's own date | `NamedByTheDatabook` |

None of them reads words. Each holds where a printed piece stands, and each refusal says how to write the sentence. What they cost:

- **Right sentences that are now refused**, with the way to write them: one date for two figures of different dates; a sentence that
  goes on about a line without naming it again; a change with no starting date ("rose by 1.8% in FY23").
- **A report that cites a figure from an unmapped sheet is for review** until a person accepts the sentence. It could be ready before.
- **Names print as the databook writes them**, in its language and capitals.
- **A session written before the third change** has its paragraphs about lines blocked when it is checked again (`NAME_NOT_PRINTED`):
  they are written again. Nothing had been delivered from this product, so no stored report was converted.
- The brief is three sentences longer, and the scripted run of `docs/TRACE.md` went from about 622,000 to about 647,000 tokens.

What is still not held, and is said in `docs/LIMITS.md`: the name typed beside the section's own total, or beside a figure Python has
no name for; which of a change's two dates the words call the start; a statement with no figure in it; what a cell pinned on the
account's own tab is. Whether a real model writes within these rules at a reasonable number of refusals is not known: acceptance E
should count the refusals by code (`review` prints them).

D was run on the slides themselves. The decks were opened with python-pptx alone and drawn with LibreOffice (not PowerPoint: it shows
what is on a page, not where PowerPoint breaks a line), and every paragraph of the report was looked for in the deck's text. What that
found, and what was changed for it:

| Change | What a deck showed before | Tests |
|---|---|---|
| the renderer is given the report's language (`report/render.py`), and the group the agent is told is in it too | a Chinese report of an English-labelled databook kept English headings and group lines ("■ Cash at bank - 余额于…" under "Current assets") while the agent had been told the heading was 货币资金, its Chinese text was measured with Latin widths, and the trial deck took a continuation heading for an account starting there; an English report of a databook detected as Chinese was titled and headed in Chinese | `Deck.test_a_report_in_chinese_prints_the_house_amounts_and_the_chinese_names` (now holds the names), `Deck.test_the_deck_is_headed_in_the_reports_language_whatever_language_the_databook_is_in` |
| a paragraph pulled back across a cut between two slots gets back the white space the cut took (`pptx/gen_packing.py::_cut_between`) | "...31 December 2023.The balance stood...": one space short of the paragraph Python had checked, in English decks whose accounts run over slots | `Deck.test_a_paragraph_that_runs_over_slots_is_on_the_slides_as_it_was_checked` |

The language was a wiring error of this product: the renderer's flag is named `is_chinese_databook`, and the first product gives it the
report's language at both its exports.

The lost space is in the packing code as it was copied, and the first product's copy has the same line
(`fdd_utils/pptx/gen_packing.py`, the bare join in `_extend_continuation_in_place`); it was changed here only. The join now counts the
white space in its offsets, so the pass also says "nothing moved" when only that space was taken: without that it asked for ever. The
same reports at seven lengths in both languages were exported with the packing as it was and as it is: the same pages, the same lines,
the same delivery, and the only differences are the spaces that had been lost (English, at four of the lengths).

### Breakdown tables

Neither synthetic databook has an account with a breakdown table, so no deck of the gate, and none of the acceptance until then, had
drawn one. Two tabs were given a second table (operating costs by property, other payables by counterparty) and the decks were read
with python-pptx at growing lengths of commentary, in both languages. The path works: the agent is told which accounts have a table,
`hide` and `show` do what they say, the table is native, inside its slot and equal to the sheet. What did not hold:

| Change | What a deck showed before | Tests |
|---|---|---|
| the total row of a second table is known by its label lowered (`workbook/schedules.py`) | a table whose last row is called "Total" was turned away as tying to no period (the row was added as a fifth component): an English-labelled tab had no breakdown table and nothing said so | `BreakdownTables`, the first |
| the slides are read back against the checked text (`report/render.py`, `LAYOUT_TEXT_NOT_AS_CHECKED`) | beside a table it draws, the renderer keeps a capped text above and below it: an English commentary of 1,565 characters came out as 945, the rest on no slide and in no finding; a "set out below" taken out of an account whose table is not drawn left "million. ." | `BreakdownTables`, the third, fourth and sixth |
| what is said about a table is what the page does (`tools/workbook.py`, `report/render.py`, and the packer's refusal handed back through `pptx/exporters.py`) | `list_accounts` said of every table "drawn under its commentary unless you hide it" while the renderer's ranking left one out; the trial deck said `drawn` of a table the packer had refused for want of room | `BreakdownTables`, the first, second, fifth and sixth |

The renderer's caps and its packing are as they were. The read-back is this product's own: it takes each account's text from the
commentary boxes and counts the letters and digits of the checked text that are not there. Its first version read a continued account
only under a bulleted heading. A Chinese report showed the other form the renderer writes, the account's name and the continuation mark
alone above the text that runs on from under a table (营业成本（续）): a commentary that was whole was reported as cut. It is read now,
with the renderer's own list of marks, and a test holds it. The same report showed why the packer's refusal could not be left on the
account: the accounts it works on are copies there (the tables are put into the report's language first), so the refusal is kept on
the generator and handed over in the delivery's extras.

What it costs: a commentary longer than the renderer keeps beside a table is refused at `submit_report` until the agent shortens it,
hides the table or says it leaves it open. Before, that deck was accepted with sentences missing.

Left alone and written into `docs/LIMITS.md`: the caps themselves; the ranking that decides which tables are drawn when the agent says
nothing (tiers of accounts by name, the one preference by account in the code); the renderer's guess of a paragraph's language from
its text; and a breakdown table's date columns in real PowerPoint.

### A box set to shrink

Asked what the page does with a commentary that is too long, the code answered before the documents did: past its tail tolerance the
renderer sets the box to shrink (PowerPoint's shrink-to-fit, 70% of the font at the least). No document of this product said so, and
nothing told the agent. One account's commentary was grown a short sentence at a time across that length, in both languages, and each
exported deck was read with python-pptx beside what the trial deck and the delivery list said.

| Change | What a deck showed before | Test |
|---|---|---|
| a box set to shrink is an overflow, with what was asked of PowerPoint (`report/render.py`) | at 1.8 lines over by the inspector's count the box asked for 93% of the font, and neither the trial deck nor the delivery list spoke of the layout: the renderer counted 2.04 lines over, past its tolerance of two, and the inspector counted inside it. Above the tolerance by both counts the overflow was said, and not that the font would change | `Deck`, the last |

The inspector already read the scale off the deck (`autofit_scale`, and a flag in its printed report); the trial deck passed on its
overflow flag only. Nothing of the renderer was changed: the tolerance, the shrink and its floor are the first product's. What it
costs: a report with a slot in that narrow band is now refused at `submit_report` until the agent shortens it or says it leaves it,
and its deck is `review_required`.

## The scope review of 2026-12-22

An independent review of the tree of `31ce1d1` (fingerprint `0af9388b9f76`) brought a script of five cases, four of them failing, and
no request to a provider. Each finding was confirmed here before anything was changed, and the tests below were written first: seven of
the nine failed on that code, the other two hold what had to stay as it was.

| Finding | What the code did | What it does now | Test (`tests/test_financial_safety.py::Scope`) |
|---|---|---|---|
| a row or a column the sheet hides | read, found by search, pinned, and a text cell in a hidden column right of the figures was handed over as a note of the account | the loader marks each frame with what its sheet hides (`workbook/visibility.py`); the one gate the agent reads a sheet through empties those cells and keeps the addresses (`sources/explore.py::shown`); a read says what it left out; a pin that takes a hidden cell in is refused `HIDDEN_CELLS`; a hidden remark is no note (`workbook/schedules.py`) | `test_a_row_the_sheet_hides_...`, `test_a_column_the_sheet_hides_...`, `test_a_formula_on_a_hidden_row_is_not_read_either` |
| a range that runs into another entity's block | only the first row of a range was asked, so a range that began in this entity's block and ended in the sister company's was pinned and printed | one rule in the source layer (`explore.other_entity`), asked for every row of the range; a read and a search hit say which cells are another entity's | `test_a_range_that_runs_into_another_entitys_block_is_not_evidence`, `test_reading_and_searching_say_which_cells_are_another_entitys` |
| `read_playbook` | the name was joined to the folder and read: an absolute path, or one with `..`, read any Markdown file on the machine into the next request | a name is one of the listed playbooks, and the resolved file is inside the folder (`tools/finish.py`); `account:KEY` as before | `test_a_playbook_is_one_of_the_listed_ones_and_nothing_else_on_the_machine` |
| formulas | the agent saw stored values only | `read_cells` with `formulas: true` gives the formula of each cell that has one beside the stored value, and names the cells whose formula has no stored value; a formula is text, never an amount | `test_a_cells_formula_is_read_when_asked_for_...`, `test_a_formula_the_workbook_stored_no_value_for_is_said_to_have_none` |

What was kept on purpose. Python's own reading of an account's figures is unchanged: a schedule's total and lines are the same with a row
and a column hidden (`test_the_figures_python_read_for_an_account_are_the_same_...`), because the Financials decide those and a total
Excel computed counts its hidden rows. Another entity's cells are labelled, not emptied, in a read and in a search: looking across tabs
of the same entity works as before, and the agent can see that the other block exists. No rule here names an account or a wording.

What it cost. The hidden rows and columns are read from the opening tags of each sheet's XML: 1.2 s on a synthetic workbook of four
million cells that pandas reads in 15 s (parsing every cell for the two attributes took 4.5 s and was replaced). Formulas are read only
when asked for, once per sheet per file.

The reviewer's script: 5 of 5, provider sent 0. The gate: 150 tests.

## The second scope review, 2026-12-22: as it was reported

The same reviewer read `6ee13de` (fingerprint `801e37bfe0d8`): their five cases pass, the gate is 150 of 150, the playbook finding is
closed. They then found the following with synthetic fixtures. The owner's decision: write them down, try the product on a machine
first, fix afterwards. What was done about each is under "One judgement of what is read" below.

| | Reported | Where they point |
|---|---|---|
| P0-1 | `propose_mapping` keeps a tab that ties to the Financials without asking whose block it is: another entity's remark came back from `get_account_evidence` with an N ref, and a section citing it was written with no mark. The first reading has the same door: when the chosen entity matches no block, every block is a candidate | `tools/workbook.py:222, 236`; `workbook/schedules.py:156` |
| P0-2 | hidden text still comes back as metadata: the sheet map's title of a hidden row, and the hidden row label given with a visible figure by a search and by a pin. The digest reads the whole frame | `workbook/digest.py:126`; `sources/state.py:233`; `sources/explore.py:349`; `report/evidence.py:506` |
| P0-3 | hidden remarks still reach an account's evidence: the fallback of `_extract_supporting_notes` scans the whole row, `_auxiliary_header_context` reads a hidden header, and the reason beside a QoE or NAV item is read from a hidden column into `page_items` | `workbook/schedules.py:1528`; `workbook/bridges.py:520` |
| P0-4 | what starts an entity block is any text cell shaped like "title - entity": a remark naming this entity inside another's block makes the rows below it citable; a sheet that tells entities apart by a column, and tables side by side, are not blocks at all; with no entity chosen, another entity can enter the set inferred from the mapped tabs. A read and a search still return another entity's cells, with the label | `sources/explore.py:194` |
| P0-5 | a pin made in this entity's block stays valid after the block's title is changed to another entity's and the workbook is read again (pinning the same cell anew is refused) | `report/evidence.py:653` |
| P0-6 | the hidden mark is missed for a namespace prefix with a hyphen in it (the regular expression takes word characters only), and `sheetFormatPr zeroHeight` is not read. They ask for a streaming XML parser here instead of more exceptions to the expression | `workbook/visibility.py:103` |
| P1 | a formula with no stored value outside the bounds of the values frame is `EMPTY_RANGE`: the range is cut to the frame before the formulas are read | `sources/explore.py:452` |

Their answer to the question put to them, whether a hidden row inside an account's own schedule stays a line: keep it in Python's
totals and the tie to the Financials, and do not hand its name and figures to the agent as citable facts. That reverses the exception
`docs/LIMITS.md` records, and it is theirs and the owner's to decide, not a fault of the code as written.

What they ask for is two things and no rule by account: one judgement of visibility and of entity scope that the metadata, the tool
answers, the contracts, the mapping and the refs already made all go through; and formulas read at the real Excel addresses.

Their line for a real model: a synthetic or anonymised databook can be tried now; a client's databook waits for these.

### For trying the page on a machine

`review` takes no session now and reads the one saved last; it prints the code and the machine, and what stopped a run or the page with
the end of the traceback (`run_crashed`, `run_refused`, `tool_failed` of the session's log, and the errors the page showed, which it
now writes to `data/logs/page_errors.jsonl`: the page showed them once and kept nothing). The lines are also saved as
`data/output/review-SESSION.txt`. Tests: `ReadingARunBack.test_review_with_no_session_named_...`, `..._what_stopped_a_run_or_the_page_is_in_the_review`,
and the page test of an unreadable workbook.

## The first run on the company's machine, 2026-12-22

Windows, Python 3.13.16, pandas 3.0.5, Streamlit 1.68.0, the code of `6b75a57`; `check` passed, the models of the gateway were ready,
the company template was found. A real databook was uploaded and a run started on a real model from the page. It did not finish.

| What the owner saw | What it was | What was done | Test |
|---|---|---|---|
| "The run stopped: PermissionError: [WinError 5] Access is denied: ...session.json.tmp -> ...session.json", every section empty, the deck a blocked draft | the save of the session renames a temporary file onto `session.json`; on Windows that fails while anything has the file open, and two saves at once shared the one temporary name. The page reads every saved session once a second while a run goes on | one save at a time, a temporary name per save, and a rename that finds the file busy tries again for about six seconds (`report/session.py`) | `tests/test_runtime.py::SavingASession` (three tests; the two-thread one failed here too, as FileNotFoundError) |
| the entity name was not found by itself | the box was filled only when the workbook named exactly one entity; the name read off the file was not offered; the language was known too late to choose the half of a two-language name; the box was filled once and never again | the workbook's names and the file's; the suggestion holds until a person picks or types; with several names the first is filled in and the page says to check it (`ui/page.py`) | `Page.test_the_entity_is_filled_in_from_the_workbook_or_from_the_files_name` |
| a button "Use the synthetic demo databook" and a model "Offline demo analyst (no model, for testing)" on a page meant for reports | both were there for trying the page | the button is gone (the workbook is still written by `demo-databook`); the scripted analyst is listed only where no model can be called, and is named "Offline analyst (no model)" (`product.page_model_choices`) | `NoProviderOffline.test_the_page_lists_the_offline_analyst_only_...`, `Page.test_the_demo_databook_without_...` |

Not known: which of the two causes of the failed rename it was on that machine (the fix covers both, and neither can be made to
happen on macOS as Windows does it; the tests put the refusal in by hand). Whether the entity box now does what the owner expects on
that workbook: what its sheets name was not seen here.

## The second run on the company's machine, 2026-12-22

The code of `0350263`, the same machine, a real databook, a real model from the page. It ended `no_progress` with every section empty and
the deck a blocked draft. The owner sent two photos of the page and asked why it keeps failing, for a page that is not ugly, and that
nobody can see another person's reports on it.

| What the owner saw | What it was | What was done | Test |
|---|---|---|---|
| `read_cells` answered `TOOL_FAILED` turn after turn, and went through later on other cells | a fault put in by `6ee13de`. The rule that keeps another entity's cells out took any text written "A - B" for a title, wherever it stood, and sorted a row's titles together with its plain texts (a name against `None`), which raises. A tenancy list, a lease term or a remark has such a text on a row with plain ones. `search_workbook` and `pin_evidence` broke on the same rows | a title is known by where it stands, over the figures of a table (`workbook/titles.py`), and one module answers whose table a cell is in (`sources/entities.py`) | `Scope.test_a_row_that_holds_a_dashed_text_and_a_plain_one_...`, `..._a_dashed_text_inside_a_table_or_beside_it_is_no_title`, `..._whose_table_a_cell_sits_in_...` |
| the run ended with nothing written | six turns in a row that brought nothing new ended a run, and a tool that broke counted as nothing new. The hint before that came once, in general words | twelve turns; after three, six and nine the agent is told which calls gave nothing and how each ended, and which sections are not dealt with; a tool that breaks says the fault is its own and that the same call will fail again; the brief says that old results leave the view, so a section is written while its evidence is in front | `B7Recovery.test_a_tool_that_breaks_does_not_end_the_report`, `..._hinted_then_stopped` |
| "Process Data" under the progress of a run | the page drew the run by calling itself every second and never came to its end, so what it had held before stayed on it | the workbook, the run and the deck are done behind the page (`ui/runner.py`); the page redraws one part of itself | `WhileItRuns`, the first |
| a list of saved reports | the page listed every session saved on the machine, whoever had started it | gone from the page; a report is found again by the key in its address (`product.page_key`) | `Page.test_the_page_shows_no_report_but_its_own` |

The gate was green on that code because the synthetic databook has no row with a dashed text beside a plain one. The tests above put one
in, and `dev/sweep_books.py` now runs every tool that reads over every sheet of the databooks in a folder: on the code of that run it
broke on most tabs of the real databooks here, on this code on none.

### A databook of three companies

One of the sweep's databooks holds the tables of three companies. On the code before:

- for two of the three, accounts were read from another company's table (three accounts for one, one for the other, and one of each in its
  report), because a tab with no table of the chosen entity gave the first table on it;
- tables of the other companies were filed as facts of an account, 126 facts for one of the three. The check of a supporting table's title
  asks whether two names share a word, and the companies of one group do.

Both are closed: such a tab is left out, with the reason, before the reconciliation and the selection (`workbook/databook.py`), and a
table titled for another company is not filed (`sources/session.py`). The other databooks read the same as before, account by account
and fact by fact, but for one account that a placeholder entity name had cost one of them.

The same files showed that the page offered dates as entity names: a line like "Balance sheet - 30 September 2024" was listed, in three of
them.

### The page

The plan asked for a page that looks and works like the first product's. The owner changed that after seeing it: a page that shows the
work the way an assistant's own page does, with a record to scroll back through, how far it has got, and which steps are the LLM's and
which are code's. The way of working is kept (the same form, the same steps after the run); the look is this product's own.

It was looked at in Chrome through the whole flow (Streamlit 1.68 and 1.50, light and dark, 1280x720 to 1920x1040): the form with one name
and with several, an unreadable file, the reading, a run, a refresh in the middle of it, scrolling back, Stop, Continue, a model's service
that fails, the review steps, a report in Chinese. What only that showed:

- **Scrolling back during a run was undone** on 1.68. Streamlit can follow the end of a container by itself, and it takes a scroll that
  falls together with a new line for its own, so a person reading an earlier step was pulled to the end again. The record follows by its
  style sheet now: the box is laid out from its bottom up, and the browser keeps the place of whoever scrolled away. Held in five tries of
  five on both versions, with an opened step still open.
- **A service that failed said only "The run stopped"**: the page knew that ending under another name than the loop gives it. The endings
  are keyed by the loop's own constants now, and a test asks for words for every one (`TheRecordOfARun`).
- **The record's height did nothing**: a container of fixed height sits in a wrapper that holds the height too.

- **The form stood still while the first workbook was read**, with the page started as it ships. Streamlit's server registers every module a
  run has loaded with its file watcher, on the thread that also sends the page; in the first run after a start that kept the page on the
  form, its button as if nobody had pressed it, for the 7 seconds a real databook took to be read. The earlier looks at the page had the
  watcher switched off and did not show it. It is off in `.streamlit/config.toml` now: the progress is there at once and nothing on the
  page waits longer than about a second. `check` says whether that file is in place.

Read again before the commit, the page named the model chosen in the list as the one at work: after a refresh that was the default one. The
run keeps the name it was started with (`WhileItRuns.test_the_page_names_the_model_that_is_at_work_...`).

### The gate

The owner: it wastes time. Measured by test, 68 of the 82 seconds of the longest module were the same synthetic databook read again. A
databook of the same options is now built once and read once in a gate, and each test gets a copy of its own (`tests/support.py`); a test
holds that a copy is as good as a reading and that one test's changes reach no other (`Reading`). The processes take tests from one list,
where before each had a module and all waited for the longest. 107 s became 25 to 35 s on the development Mac, with no test taken out and
23 more in it (180).

## One judgement of what is read, 2026-12-22

The findings of the second scope review, fixed on the owner's word. Each was confirmed by a failing test first. The two reviews and the
databook of three companies had found one fault in one reader after another: every reader had a check of its own, or none. The judgement
is made once now, in `workbook/scope.py`, and it travels with the frames. *Own* cells are the sheet without the other companies' cells:
Python computes an account's figures from these. *Shown* cells are the own cells without what the sheet hides: whatever becomes words or
a ref for the agent is read from these.

What is written below of how the company was settled, by the names and the figures, was the rule for a few hours. The third review the same
day took it back ("The third scope review").

| | What it does now | Tests (`tests/test_scope.py`) |
|---|---|---|
| P0-1, P0-4 | whose a table is, is read from its title, or from the column or the header row that names companies; the company the report is on is settled for the whole workbook before anything is read, and when nothing settles it the person is asked. A Financials sheet of another company is refused. No tool returns another company's cell | `WhichCompany`, `SeveralCompanies`, `Layouts` |
| P0-2, P0-3 | the sheet map, the search, the label beside a figure, the notes, the supporting tables and the reasons on the QoE and NAV pages are read from the shown cells. Words were hidden in fifteen places of the synthetic databook, each beside a word the sheet shows, and everything an agent can be handed of it was searched for both: before, eight of the fifteen came back | `Hidden`, the first two |
| P0-5 | a pin is asked again whose its cells are and whether the sheet shows them when the workbook is read again. What was computed from it and what cites it end with it | `PinsHeld` |
| P0-6 | the marks are read with an XML parser, tag by tag. A row or column of no height or width counts as hidden. A default of hidden rows (`zeroHeight`) is about rows the file does not write (looked at with LibreOffice, not Excel). A workbook whose marks cannot be read is not read | `Marks` |
| P1 | formulas are read at the addresses of the sheet, also where no value is stored | `Formulas` |
| a hidden row of an account's schedule | as the reviewer advised: it counts in the total and in both checks, and its name and figure are not handed over | `Hidden` |

The Financials stay whole, and a hidden row the total of a QoE or NAV page adds is still drawn on it: a total has to add up. The delivery
says both. `docs/LIMITS.md` has the rules as they are.

### What trying to break it found

Before it went back to the reviewer it was tried on wordings and layouts the tests did not have. Each of these was in the new code, was
found on a synthetic workbook, and has a test now:

| Found | What it did | Now |
|---|---|---|
| titles in the other order, "NAME - Accounts receivable" | every account was taken for a company, and the page asked which of eleven the report was on | the side that is an account's or a statement's name is the subject (`mappings.yml` has the names) |
| headings after the dash: "- Ageing", "- Breakdown" | the same | the Financials' figures say whose the tables are. On the databook of three companies 21 to 23 of the 22 to 25 tables of the company a Financials sheet is of come to its figures, and two or three of each other company's |
| one table titled with a heading in a workbook that names its company | left out without a word | left out still, and said on the page before the run and in the delivery (`LEFT_OUT_HOLDS_ITS_FIGURES`) |
| the company's name alone over a table, or far above it, or with its legal form in one tab only | not read as a title, or read as another company | read, once the name stands over tables of two subjects |
| the first column of "Indicative adjusted" hidden | the stage is written once, over that column: the ones beside it were read as the stage before, and the account lost its periods | the header rows are read whole. Only the columns shown give figures |
| the column of the latest period hidden | the period was gone, and the one before it passed for the latest | the period has the Financials' total and no lines, and the account says why |
| the row of dates hidden | the account was not read | read |

Naming the company of the three-company databook had also cost it accounts: a small table titled with the company was taken in place of
the account's own, untitled one. The tab's first own table is the account's now.

Read against `2fe5a3a` on the five databooks here, account by account and fact by fact: three are the same. In one, naming the company
gives an account back, and three accounts that were held to nothing now tie in every period. In the databook of three companies a report
holds one company's accounts, 16, 18 and 19 of them for the three, each tied to that company's Financials or nil there.

Two readers nothing called went out with this (`sources/investigate.py`, `workbook/text_export.py`): both read a sheet whole.

## The third scope review, 2026-12-22

The same reviewer ran the acceptance on `e862eaa` (fingerprint `72339d8727cc`), offline, with two scripts of their own. The gate was 212 of
212 and their five old cases passed. The commit did not: seven findings of the first order, two of the second, and two of the nine choices
put to them not agreed with. Each was reproduced on that code before anything was changed.

| | Reported | What it was | Now | Tests |
|---|---|---|---|---|
| F01 | the Financials in another workbook, with two companies' statements on the sheet: the accounts were held to the other company's | that sheet was read by itself, past the judgement | `scope.statements` hands out the statements of any file, and the function that reads them opens none | `Rollup` |
| F04 | a line hidden on that sheet was named to the agent, and the delivery did not say that it hides one | the same | the same | `Rollup.test_a_line_it_hides_...` |
| F02 | a remark "Comment - COMPANY" written inside another company's table brought the rows under it into the report | a text shaped like a title counted when it named a company the workbook knows | a table begins where headers stand under its title | `SeveralCompanies.test_a_remark_in_...` |
| F03 | a formula with no stored value, under another company's table, was shown | whose it is was told by the filled cells at its left, and it has none | the same judgement is asked for its address | `Formulas.test_one_in_another_companys_...` |
| F05 | a company named on hidden rows only was named in the task | the name that settled the reading was also passed on | it settles whose a table is, and is said to nobody | `Hidden.test_a_company_named_only_on_...` |
| F06 | a run continued after a row was hidden sent the model that row again | the conversation of the run before was sent as it was | a conversation belongs to one reading of the workbook | `test_runtime.AnotherReading` |
| F07 | the page filled in the first name of the alphabet and passed it on as the person's own | the box could not tell its suggestion from an answer | the page asks; what it filled in by itself settles nothing | `Page.test_whose_the_tables_are_...` |
| F08 | an account left out although it ties was not pointed at | the comparison wanted figures of four digits, and a small account has three | two figures of one row that stand in one row of the Financials | `WhichCompany.test_what_was_left_out_...` |
| F09 | two hidden rows in a table beside a schedule cut it in two, and the half without the header was lost | the table was looked for on the shown cells | where a table is, is asked of the whole frame; what it says, of the shown cells | `Hidden.test_a_table_beside_...` |
| G01 | a list headed "Company" that names only another company was read | such a list counted only when it named the report's own | the header is enough when the workbook knows the company | `SeveralCompanies.test_a_list_of_companies_...` |
| G03 | with few titles in a workbook everything was read, and a finding said so afterwards | reading too much was thought the smaller fault | the person is asked first | `WhichCompany`, most of it |

G02 stays as it was: a name in brackets, after a colon, an em dash or a dash without spaces is not read as a title. The reviewer asked for no
more rules about dashes, and `docs/LIMITS.md` says it.

### What was changed instead of patched

Three reviews in a day had found faults of the same two kinds, each time in a place nobody had thought of. So the way of doing it was changed,
twice.

**Python picks no company.** There had been a rule for each case: the name on most tables, the one whose totals come to the Financials, a word
shared with the name typed. For each there is now a synthetic workbook on which it reads another company's figures. The rules make a
suggestion; a person answers, on the page or with `--own NAME`, before anything is read. It costs a question on every workbook that has a
bank, a phase or an ageing in a title. Python still settles alone what is not open: a workbook that names nobody, a name typed as the tables
write it, the only name there is when it is on most schedules or on the Financials.

**No function goes round the judgement.** Seven functions opened the file by themselves when their caller handed them no frame, and one always
did (the unit of the statement tables). They ask for the frame now, and a test has the list of everything that opens a workbook, with what
for (`WhoOpensTheFile`; on `e862eaa` it names these eight and the reader of pictures below). A second test asks no reader at all: it runs a
scripted agent over a whole report and looks through everything the model was sent for a text or a figure that stands only in what was left
out (`Sent`). On `e862eaa` it finds F01 and F04. Its workbook is built with such a sheet; where it would come out is written nowhere in it.

### What trying to break it found

| Found | What it did | Now |
|---|---|---|
| "Alder" typed for a report on Alder West, whose own tables have no title, in a workbook with one table titled for Alder East | hers was read as this report's: a part of a name was enough | a part of a name settles it only for the workbook's own company, the one on most schedules or on the Financials |
| a group's name in the headings of every tab, or "Alder Group - Databook" | not chosen, it closed every table, and nothing said why | the page asks for it by name, and a reading with no schedule left says what to look at |
| a link back to the index beside a title | the title was not read as one, and the table was this report's | a text whose column holds nothing else may stand beside a title |
| the label of a pin | the agent's own words from before went into the new conversation with the list of pins | the list says "pinned before the workbook was read again" |
| the unit of the statement tables | read from the first rows of the sheet, another company's when her statements stand first | from the report's own statements |
| "Select all", which Streamlit since 1.66 puts at the head of such a question | one click, and every company's tables are the report's | switched off. Only the look in a browser showed it |

The reader of the pictures on a tab went out (`workbook/image_support.py`, with the part of `sources/tab_context.py` that asked for it).
Nothing here called it, and it read a tab whole. Pictures were not read before either; `docs/LIMITS.md` says so now.

Read against `e862eaa` on the five databooks here, one of them once for each of its three companies, account by account and fact by fact: the
same in all seven readings. `dev/sweep_books.py` on them: no tool broke, and of 312 texts and figures left out none was sent.

The gate: 233 tests, 212 before, in about 50 s; also with the versions of the company's machine and on Python 3.9. On `e862eaa` 22 of the 46
of `test_scope`, the five of `AnotherReading` and the two of the page's question fail. The reviewer's two scripts were run again: each
finding reads as it should, with no request to a provider.

### Seen and left

- **A line of text in the row over a tab's title** can keep Python from telling which account the tab is; the agent sees the tab as not
  matched and can propose it. Seen on the synthetic Loans tab, which ties to nothing as built. The same before this change.
- **A table beside a schedule in whole thousands** loses the rows of four digits, all of them when the first is one: they are taken for years.
  Counted on the databooks here with that rule narrowed to the years there can be: not one fact more. Left as copied.

## The third run on the company's machine, and the fourth review, 2026-12-22

### The run: refused, and given up after ten seconds

A real databook, from the page: "The run stopped", 0 of 22 sections, `RateLimitError: Error code: 429`. The configuration was right. A request
of 11 tokens to the same model went through minutes later, and this product's own requests had gone through on that gateway the same day.

Seen again here with the real SDK against a gateway of our own that refuses: the SDK sends a refused request twice more by itself, within two
seconds, and the provider tried three times, 2 and 4 seconds apart. Nine requests in ten seconds, each counted against the same limit, and
then the report was given up. A limit is counted over a minute or longer.

Now a refusal for a limit is waited for (`docs/ARCHITECTURE.md`, "A service that does not take the request"), the page counts down to the next
try, Stop ends it at once, and Continue goes on from there. Against the same gateway a run refused three times waits 35 seconds and is handed
over; when the service says how long, it waits that long. Which limit that gateway has, of requests or of tokens in a minute, is not known.
`review` prints the size of the refused requests and what the answer's headers say.

2026-12-23: the run's log was read on that machine. It had made 70 tool calls, every one answered, before the refusal, and had written nothing. So
the service did answer at first, and the limit was met on the way. A request carries the whole conversation, up to `agent.context_tokens`
(60,000), where the first product sent about 5,000 at a time: what a run asks for in a minute is few requests and many tokens. The provider
publishes 15,000 requests and 1,200,000 tokens a minute for that model, for an account as a whole, and a gateway in front of it can set less. On
2026-12-17 the provider's own limit had come through this gateway as a 500 with its code inside; this one was a 429 with nothing in it.
`review` prints the most requests and tokens in a minute and the size of the last requests, also for a run made before this, so the next word on
which limit it is comes from that log.

The same day, from that log: 31 requests in about a minute, 1,162,637 tokens in the last minute, the last request 68,684. The next would have been about
70,000, and 1,200,000 is what the provider allows. So it was the provider's limit of tokens, and this product that reached it; the guess of a
lower limit in the gateway was wrong. Three things came out of it.

1. The room was 60,000 by our estimate and 68,684 by the provider's count, and nothing had been taken out. Figures and cell addresses are about a
   quarter more tokens than the estimate says. The room is now held against the provider's count.
2. The room was small for the model (it takes a million) and for the work. Played again on four local databooks, in the shape of that run and counted
   with the model's own tokenizer: with room for 60,000 three of them lost what they had read three times and made 19 to 26 requests more, for the
   same tokens in all; with 90,000 or more nothing was lost, the largest request was 87,000. It is 120,000 now.
3. The same runs took 2.1 to 3.9 million tokens with every section written once and nothing looked at again. A budget of 4,000,000 would have ended
   the next real run even without a 429; before these changes one of the four did end on it. It is 12,000,000 now. Most of a request is what the
   one before it held (94% was cached in that run), which is billed at a fraction and counts in full against the limit a minute.

And a run now asks for at most 800,000 tokens in any minute (`agent.tokens_per_minute`): the limit is the whole account's, so a run that takes all
of it stops other people's work too. Against a stand-in service that refuses above 1,200,000, the four runs met 0 refusals (3 to 11 before) and
took 2.5 to 5.3 minutes. `config.example.yml` no longer sets these numbers: a copy of it kept the numbers of the day it was made. `check` prints
the ones in force and which of them config.yml sets.

`check` on that machine had one problem to report: three files that an earlier version had and this one has not. The new copy was laid over the
old one. Nothing imported them, and they changed the code's fingerprint, so the run could not be told from one on changed code. `check` holds
the folder against `docs/PROVENANCE.json` now, names such files, and says what the fingerprint is without them. The fingerprint of that
machine came out exactly as `37e0e75` with those three files.

### The fourth run, 2026-12-23: it writes, and talks itself to a stop

No refusal of the service in it. The model read for about 40 turns, wrote five sections and ended `idle`. What the page's record shows:

- **It repeated itself.** It had written a section with the ref next to the one it meant, saw the wrong name printed, and went over what it
  remembered of the evidence, the same three lines, to the end of the reply: 8,000 tokens and no call. The loop sent all of it back and the model
  did the same twice more. The third such reply ended the run. The person pressed Continue, it asked for the evidence, and the next call was right.
  Now only the start of such a reply is sent back, the model is told that a tool answers what a ref holds, and what it asks next is answered in
  full. A run ends after six replies in a row that call nothing (three before), with the state of the report told after the third. Not known: whether
  the model repeats itself as often without its own text before it. The stand-in in the test does only when it reads itself.
- **One refusal came three times.** `NOT_ITS_ENDS` spoke of "the sentence" and the model put a comma where a full stop was asked for. It quotes the
  sentence now and says that a comma does not end one. The rule is as it was.
- **It read each account twice**, as evidence and as cells, and asked for two tabs with hidden columns seven times. That is the model's to decide;
  it cost about 30 calls.

### The same report continued, 2026-12-23: one sentence refused some fifty times

Continued three times, the report came to 12 of 22 sections and stayed there. Each run ended `no_progress` on the same section. From the record and
`review` of that session:

- **The sentence was right and the rule was wrong.** It said that revenue is all of one line and what one tenant's part of it was on three dates. The
  first name had no figure of its own, `NAME_NOT_BESIDE_ITS_FIGURE` gave the next figure to the first name printed, and nothing but leaving that name
  out could mend it. A name right before its figure is enough now, and a name with no figure is passed by. Two names in one order and their figures in
  the other are refused as before. The refusal also says that a name the model types itself is not counted.
- **The model sent it again because it had it before it.** Twelve attempts a run, one like the other, with the note after three, six and nine of them;
  and a run that was continued began with those of the run before. They are taken out of its view now, every third turn, and it is told what was
  refused and why. The run goes on with other sections instead. A text that is still refused in the end leaves its section open for a person. It
  was considered to keep a text after three refusals with an orange mark, and left out: an amount under the wrong name is what the rule is there for.
- **The service refused it three times** after all, for 5 to 10 seconds: 1,148,353 tokens in one minute. Each continued run began to count at
  nothing. The count is the process's now.

What it cost is mostly those attempts: 9.8 million tokens in, 97% of them cached. Not known: whether a real model does go on elsewhere when its
attempts are gone. The stand-in in the test does.

The owner is filling the databook's remarks for the QoE and NAV items, to show the page with them. Tried on the synthetic workbook with a remark beside
every item: the slides printed each of them whole (up to 200 characters without another page, 290 took one more), and the model was shown them without a
ref, so it could write of an item and not cite why. A remark beside a row is a note of the page's evidence now, and the item names its ref
(`remark_ref`).

The gate: 256 tests, 252 before. On `62989b8` the new ones fail.

### Two reports finished, 2026-12-23, and a page that would not show them

On `4f4b4877556a`. The report that had stayed at 12 of 22 was continued and handed over, and a new one was written from the page in one run.

| | Continued | New, from the page |
|---|---|---|
| Sections | the last 10, and all 22 gone over again | 22 |
| Requests, tool calls | 145, 234 | 103, 210 |
| Tokens in, of them cached | 11.5 million, 98% | 8.2 million, 97% |
| Refusals of the service | 0 | 0 |
| Held back by this product | 591 s | 349 s |
| At work besides | 6.3 min | 5.8 min |
| `write_section` refused | 15 of 120 | 21 of 49 |
| Attempts taken out of view | once | four times |

The new one is the first evidence that a real model goes on once its attempts are gone: it happened four times and the run was handed over.

**The page failed on both.** A breakdown that does not add up to its total marks each of its figures, the page drew an "Accept" button for each mark, and
all of them had one key. No synthetic report had two marks of a kind on one paragraph. There is one button for a kind of mark now, which says how
many figures it is about; accepting was by kind already.

`review` names the rules that paragraphs were refused for. 21 of 49 is a lot of rewriting, and `NOT_WRITTEN` did not say which rule to look at.

The gate: 257 tests, 256 before.

### The first deck looked at in PowerPoint, 2026-12-23

A report on `c2935765ad19`, of a databook with a remark beside every QoE and NAV item: 22 of 22 sections in one run, 76 requests, 5.4 million tokens in,
4.2 minutes besides 206 s held back, nothing refused by the service. Every cause given on the two pages came from the databook (the run before, with no
remarks, inferred 6 of 7 on the QoE page). Seven slides were photographed. What they showed, and what was done:

| On the slide | Why | Now |
|---|---|---|
| a remark, and then the same remark in nearly the same words | the page prints the databook's remark, and the paragraph of the item, which rested on it, said it again | a paragraph with four fifths of its characters in runs the remark has too is not printed, and not kept when it is written: the tool says the page has it |
| a remark ending "...full stop, bracket", and one full stop more | the joint took a full stop off the end only | a bracket after a full stop is an end |
| the adjustments listed again under a subtotal that had a remark of its own | a row listed as an item was not counted as listed | it is |
| lines of the two pages beginning with a full stop or a comma | these pages never had the line-break rules, the language and the East Asian font the other pages have | they have them |
| a blue heading over an empty right half | the empty column's text was cleared and its heading was not | the heading is made invisible where it stands. It is not taken out: slides with such shapes taken out came out blank once |
| orange on two breakdowns that do add up | the contract adds every line as one flat list, and the tab gives its account twice | no mark when the flat sum is two or three times the total, or when the lines the paragraph names are the total. Of 26 such breakdowns in five databooks here 18 are of the first kind |
| names with an asterisk in front | the sheet's pointer to a footnote | left out of the name |
| "the balance was 100, mainly 500" | a line before its provision, with nothing to say so | the evidence says of such a line that it is larger than the account |
| the summary calls the largest asset outside the report | it has no tab, and the list of such lines did not say what that means | the list says they are in the Financials and its totals |

A report written before keeps its paragraphs and is exported anew without a model: a name printed with its asterisk is printed again without one and not
called changed.

The page's NAV & QoE step showed only what the model wrote. It shows each item now, in the order of the table, with the databook's remark (CODE) and what
the model adds to it (LLM). `review` says how many items a page has and how many carry a remark.

Left to a person: a remark written one row too low (the reader puts it where the sheet has it), and the tab of the asset that has none.

The gate: 265 tests, 257 before. On `7bacece` the eight new ones fail.

### The same deck exported again, 2026-12-23, and what a server needs

Exported on `7b45f453b4d9` with no model, seven slides photographed again. The nine faults above were gone but one, and there were others:

| On the slide | Why | Now |
|---|---|---|
| "较2023年末50.0万元" all over the statement pages: more, or less? | the writer had put the direction in the form (`{{D1|down}}`), Python had checked it and printed the amount alone | the direction is printed unless the clause has it. An earlier balance measured against the later one is said to be higher or lower by it |
| a name, and the same name again in a bracket | the writer typed the name and put the handle behind it | printed once, the databook's |
| the blue heading over the empty right half, still | the first repair looked for the name the bar has in the template here | the finished slide is asked whether anything stands under a bar, whatever the bar is called |
| "testing demo" in every title | the entity was taken from the name of the file by the page before this one, and saved | words that belong to a file are left out of it, in a saved report too when the title is printed |
| a remark, a sentence of the paragraph's own, and the remark again | the paragraph as a whole was no repeat | the end of a paragraph that says the remark again is left out |
| 千元 in one paragraph; the net assets in 万元 beside the same figure in 亿元 | a note's own unit, typed; a second formatter with another threshold | one way of writing an amount |

All of it happens when a deck is printed, so a saved report is exported again and needs no model. What a person had accepted stays accepted.

Left alone: a paragraph that ends without its full stop. The renderer takes off a full stop that would stand alone on a line, which the owner asked for. A step that
put it back was written and taken out again the same day.

For a server, the first product had two things this one had lost: a start-up check that says whether the data can be written, and a way to get the usage
and the logs from the page. Both are back. The code of the day no longer works from the date alone, because the word it was mixed with stood in a public source.
The usage lines had no report on them since 2.0; they have now.

The gate: 381 tests, 371 before.

The same day the owner found that too many steps. `make_deploy_package.py`, which the first product had, is back and makes the server's zip in one command; `clean_up.py` takes
the old code out of a folder that was updated by laying copies over it, and moves what git does not have to a folder beside it. The code of the day needs nothing set up: without
`admin.unlock_secret` it is made from the API keys, which the server's `config.yml` has too. The zip was unpacked over the first product's folder, and a report was made there from the
page. 383 tests.

The page is light for everybody since then. It had followed the browser, and the owner's is dark; they want it white. The dark palette went out of `ui/settings.py`: with one palette
Streamlit has nothing to follow a browser with. Black text on a dark page, which they had also seen, did not come up on 1.68 or 1.50 here, so what caused it is not known.

### The page: one column

The owner: nobody uses the left column. It is gone. The model is chosen in the form, and over the report once there is one; a section is chosen in
a row over its text, with a dot only where a person has to look. Looked at in Chrome on Streamlit 1.68, dark at 1536x864 and light at 1366x768:
the form, a run that waits, a run at work, every step of the review. That showed two things no test did: the note of a wait had the dashed
frame of an empty box, and the line under the model's name pushed the row apart.

### The fourth review

The same reviewer on `37e0e75`: 233 of 233, ten of the eleven findings closed, and F06 open again in two ways. Both were reproduced first.

| | Reported | What it was | Now | Tests |
|---|---|---|---|---|
| R01 | the workbook is read anew, and `read_report` gives the model a paragraph from before that cites nothing | only a paragraph with a source that no longer holds was set aside, and one without sources has none to fail | a paragraph that cites nothing is set aside too, with its section, and kept for the person | `test_runtime.AnotherReading.test_a_paragraph_that_cites_nothing_...` |
| R02 | the file is saved under a run: `read_cells` answers from the new one, `search_workbook` from the old, and the model gets both | the file was looked at by the tools that read it again, each for itself | the loop looks at it before every request, after the tools have run. Two readings in one conversation do not happen; a file that cannot be read again ends the run and says so | `AnotherReading.test_a_file_saved_under_a_run_...`, `..._that_cannot_be_read_again_...` |

Neither happens on a databook freshly uploaded and left alone while the run goes on.

Two remarks on the tests that hold the one door were left as they are: `WhoOpensTheFile` sees direct calls only, and `Sent` passes over short
words, small figures and text that only a formula has. The reviewer called neither a fault, and the code is meant to be held by the frame it is
handed, with the tests behind it.

The gate: 245 tests, 233 before. On `37e0e75` the new ones fail.

### The review of 416a7f4, 2026-12-23

Seven faults of the runtime, each shown with a script and no model. All seven were seen again here before anything was changed.

| Fault | Now |
|---|---|
| a section call refused for its table choice had already replaced the text; an answer over 24,000 characters was called an error with the change made | a tool that changes something decides first and changes last; a change that was made is answered as made |
| the same paragraph written again, or a hand-over turned back with the same list, counted as progress, to the end of the budget | an answer this run has already put before the model is nothing new, whatever tool gives it. The same computation or pin is one ref |
| calls after `submit_report` in the same reply were carried out | they are answered `NOT_RUN` |
| two reports that asked at the same moment each saw an empty minute | a request takes its room before it is sent, and gives it back when it is not answered |
| the room of a request was kept only while there were old tool answers to take out | long texts of the model, then the latest answers, then the conversation itself; nothing larger is sent |
| a workbook saved while a refused request waited: the request was sent again as it was | the file is looked at after every wait |
| a used-up quota was waited for ten minutes | an unpaid bill or a used budget ends the run at once; `insufficient_quota` gets about two minutes |

**The last one is not done as it was asked.** The review wanted `insufficient_quota` to end the run. Alibaba Cloud's list of error codes gives that code, with the
sentence "You exceeded your current quota, please check your plan and billing details", for its limit of tokens a minute, which is what refused the runs of
2026-12-22 and 23. Ended there, a run that needs a minute's wait would be lost. OpenAI uses the same code for credit that is gone.

**Tried and taken back the same day.** A write that changed nothing was to keep the section's revision and say `unchanged`, and answers of the runs before counted as
known. A person's "Rewrite with the LLM" then stood still: the model read again what it had read in the run before, wrote the same text, and after three turns
its work was taken out of its view. The answers of this run alone are compared, and a write is a write.

### The review of 02033ff, 2026-12-23

The seven looked at again, and five faults beside them, each seen again here first.

| Fault | Now |
|---|---|
| a gateway that refuses the `tools` parameter: the request went out again at once in the json protocol, with a row that had been hidden meanwhile. The file was looked at after a wait, and this one has no wait | `loop.py::ready` is called right before every time a request leaves, the first one too, and nowhere else. It looks for Stop as well |
| "insufficient_quota: account billing disabled" was waited for, nine minutes after one answer in the run | codes and words that say the account or its plan is closed end the run at once, whatever was answered before |
| the room of a request that failed was free, and the report that waited for it went on to the end of its minute | the wait looks for room four times a second. The log has `wait_over`, for the page's countdown and `review` |
| a paragraph of 29,599 characters was written and could not be read back | `read_report` answers a section that is too long with its paragraphs' ids, lengths and beginnings; `paragraph` and `offset` read one of them |
| the first request of a run was held to the limit without the tools, about 3,700 tokens | they are in the estimate from the first request on, for the limit and for the minute |

**On the words of a refusal.** The lists of errors of Alibaba Cloud, OpenAI, Kimi and Zhipu were read for the second. OpenAI has a code for each case now
(`credit_balance_exhausted`, three `..._spend_limit_exceeded`), Kimi and Zhipu say it in a sentence. A bare `insufficient_quota`, a limit that names the account and
an account held up for a moment are waited for as before, and each is in the test. OpenAI's `x-should-retry` header is not read: its page speaks of it for a 503 only, and
taken for a limit of the minute it would end the runs that the wait was made for.

### One sentence, and the report ended there, 2026-12-23

A run on the company's machine read for 69 turns, wrote two sections, and sent one sentence about a small account until twelve turns had brought nothing. Continued,
it began with the same sentence. Three things came together:

| What happened | Now |
|---|---|
| "At the end of 2023 the balance was {it}, of which one line was 0": the 0 was the line's figure of the latest date. The refusal was right and said that "one of the figures has no date of its own", not which, so the model moved its commas and full stops about | a refusal over dates says of each figure which ref and date it is, and for one whose date the sentence does not name, the ref of the same line at the dates it does |
| in one turn of the twelve the model had the right figure, with "collected in 2024" after it. The year was taken for a figure's and the sentence refused, with the advice to print a figure's period. With its attempts taken out of its view, the model lost the right ref again | the refusal says that a date on which something happened goes into a sentence of its own with no figure in it. That sentence was always let through |
| the run ended on one sentence, with most sections not begun. The note had said that another section could go first | a section refused in three turns in which nothing else was done waits until the others are dealt with (taken out again after the review of 7afac68, below). When only such sections are left, the note says that they can go to the person with a reason |

**Not loosened.** A year beside figures of another date is still refused. By position it cannot be told from "{the figure of 2023}, at the end of 2024", which would be false.

**Tried and taken back the same day.** The count of refusals was first kept by the tool, three and the section was closed. That closed one that was being put right step
by step, with evidence read in between. The loop closes it, and only when the run has stopped getting anywhere.

**Seen and left.** "Of the balance at the end of 2023, the line was {the figure of September 2024}, collected in 2024" goes through: the year stands beside a figure of that
year. And a share was printed beside a figure it is not the share of: nothing holds a share to the figure before it.

### The program goes on by itself, 2026-12-23

The run above stopped twice and waited for a person, who had nothing to decide: they pressed Continue. Asked for by the owner: the program does that.

| Ended for | Now |
|---|---|
| twelve turns with nothing new, six replies that called no tool, four replies nobody could read | a new conversation begins from what is written, with where the report stands and why the last text of a section was refused, and the run goes on. Again as long as that brings a further section |
| the budget, the service, the file, Stop | as before: a person looks |

**Why a new conversation.** The old one, without the attempts that got nowhere, was given to the model three times already in those twelve turns. At a temperature
of 0.1 a fourth time would bring what the third did.

**What it costs.** A run that really is stuck ends after about 26 turns where it took 13, on the budget it was given. A new conversation reads again what it needs of the
workbook. A script that expects `no_progress` within 14 calls (two of the reviewer's do) sees `budget` when it is given 15.

**Not known.** How a real model uses the new conversation: whether it writes account by account, or reads the whole workbook a second time.

### The review of 7afac68, 2026-12-23

Its script was run on the code as it was and showed all three. The two rules they are about were a day old.

| Finding | Was | Now |
|---|---|---|
| R08 | a section refused in three idle turns was closed until the others were done, to a right sentence as well: the model read the evidence again, wrote it correctly and was turned away | the rule is out, and `COME_BACK_LATER` with it. A text that holds is written whenever it comes. The note says to go on with another section, and a run that still gets nowhere goes on in a new conversation, which begins with that note |
| R09 | a rewrite in a finished report went on by itself once at most: every section was dealt with before it began, so it never got one further | what counts is how many of its sections no longer say what they said when the run began. The same text written again does not count. The new conversation is told which are still as they were; the note no longer says of a rewrite that has changed nothing that every section is dealt with |
| R10 | a part of a long paragraph was 6,000 characters whatever stood on it: with a mark on every ten, an answer of 57,710 | a part is halved until the answer fits, to 200 characters at the least. The marks of one sentence with hundreds of figures all stand where it begins: fifty are shown and the rest counted |

The review of d445f5d, two days later, found the three closed and one thing missing in the second (R11): words moved from the body of a QoE or NAV page to its band were no
change. All that a call may say of a paragraph is compared now, and a test holds that list to the tool's own.

**What taking the rule out costs.** A model that pays no attention to the note sends the same sentence for twelve turns, not three, before the new conversation takes it away.
No real model has been seen with either.

### The review of e49c431, 2026-12-25

Twelve findings, put right in eleven commits (F2 and F3 are one), each with the reviewer's inputs as its test. Their own scripts were not on this machine, so the cases
were written again from the text of the review.

| Finding | Was | Now |
|---|---|---|
| S1 | the folders of the product before this one, with a key and clients' workbooks in them, were stopped by nothing but a person's care with `git add` | both are ignored, the privacy check knows the files of a session by name, and `ad-hoc/workbench/hooks/pre-commit` runs it (`git config core.hooksPath ad-hoc/workbench/hooks`, once on each clone) |
| F1 | a date after a company's name made another company's table this report's | the words of a date are taken off a title before a company is looked for in it |
| F2, F3 | the direction of a difference was read off the order of the dates in the clause, and an acceptance went along when 高 became 低 | where the clause can be read either way the amount is printed alone and the writer is told to say the word. An acceptance is of the printed words |
| F4 | a name printed with no figure of its own was passed over in silence | the writer is told, and whose the next figure is; the lineage keeps it |
| F5 | half a sentence of an item was left out of the page as a repetition of the remark, with the mark that stood on it | only the remark word for word is left out. What is close to it is told to the writer |
| F6 | the mark on a breakdown that does not add up was lifted by any lines that came to the total | the writer works the sum out with `compute`, and the lineage names it |
| F7 | a pin was held to the text of its cells only | it is made again as it was asked for, and ends when the period, the unit or the names come out otherwise |
| F8 | a title over no table was left out of the reading with nothing said | a person is shown it, before the run and in the delivery |
| D1 | two windows on one report saved over each other | one program works on a report at a time, a save over what another wrote is refused, and a page takes over what was saved elsewhere |
| S2 | no provider's certificate was checked | it is, against the machine's own, those httpx brings and a named file. One that fails ends the run at its first request, with nothing sent |
| D3 | a `Retry-After` of 0.01 was obeyed some 60,000 times, each refusal kept in the report's file | never less than our own pauses, thirteen requests at most; the waiting of a run counts once it is longer than the run's minutes |

**What an existing report shows for it on its next export.** A comparison backwards in time that was right prints its amount without 低 or 高 until the writer says it (F2). An
item that says the remark again in near words prints it twice until the agent has rewritten it (F5). A breakdown whose total is a line the first product's rule had found goes
back to orange (F6). A run continued on it is told all three.

**Tried and taken back.** For F2, a list of words that turn a comparison round, which is what the review asked not to be made longer. For S2, `certifi` by itself: it is
not in `requirements.txt`, and httpx hands its certificates out.

**Seen and left.** Of two paragraphs written for one item of a QoE or NAV page the last is printed, and nothing says so.

### The report on 39 databooks, 2026-12-28

A reviewer ran the product at d445f5d over 39 databooks and 96 older decks, in real PowerPoint, and wrote down 23 findings. Thirteen commits came between that
code and the start of this round, so each finding was first tried on the present code with a made-up workbook. What still stood in Python is below, one
commit each, with the made-up case as its test.

| Finding | Was | Now |
|---|---|---|
| F02 | a period on which tab and Financials disagree had a vote on the sign the account is written with, and its total was in the Financials' sign among totals in the tab's: a balance that fell was said to rise | the sign is read off the periods the two agree on, and every total and change of an account is in it |
| F03 | the statements were read with the columns their sheet hides | a hidden period is out of the report and the delivery names it. A balance sheet that does not balance is shown to a person |
| F04 | seven names in `mappings.yml` belonged to two accounts each, and a line of nil took the place of one of tens of millions | a name belongs to one account, and a test holds that |
| F05 | a figure with no name under an account's total was called what the line above it is | under the total a line needs a name, and a row that repeats the dates is another table |
| F06 | an audited column between two adjusted ones was titled adjusted | the title names the stage of that column, the writer is told, a person is asked to look |
| F07 | the writer was told to pin the figure of a line no tab was found for, and the pin was always refused | it can be pinned. The delivery and `list_accounts` give such a line's amount and share, the largest first |
| F08 | a date the sheet breaks over two lines made a table's head higher than planned, and the source line lay over the total | one line from the reading on, counted by the planner and the renderer from one measure |
| F13 | the last of several totals was held against the Financials, the nil of a working note or of a check too, and the account was left out | the total with figures in the most columns |
| F14 | the last small line under a parent was printed again beside it | the run of lines that comes to the parent, or leaves the least |
| F15 | a control without a label over the headers was no control, and the delivery said that the workbook had no such table | a row whose every figure is the Financials less the table, by formula, is the control. A tab that is not taken is named with the reason |
| F16 | "30 Sptember 2022" was the name of a company, 2023/6/31 a period of a bridge | a date, and unreadable |
| F17 | a tab that ends a year early gave that year's balance as the latest | the evidence says where it ends and has the later totals of the Financials |
| F18 | the pass that marks the slides asked every run for its colour, and python-pptx wrote an empty fill into those that inherit one: black titles | the colour is read from what is there |
| F09, F01 | a sign or a point a figure lost on the slides was not seen; a typed amount passed when any figure had its digits; lines that come to more than their account were said to make it up | the signs are counted; the reviewer is told which figures a typed amount is; the writer is told of the sum (`MORE_THAN_THE_TOTAL`, no colour) |

**Not taken over.** Its experiment on lowering the warnings, which made a deck worse, as it says itself. A rule on what a paragraph must contain (F10), on Chinese names in an
English report (F11) and on repeated words (F23): each needs the sentence read.

**What an existing report shows for it on its next export.** Five reports made by the code before (stand-in, real databooks) were opened, exported and continued. In three nothing
was written otherwise. In one the other payables and the summary were red, for the nil that F04 is about. In one a line that was a note under the total was gone from an account:
the refs behind it had other numbers, so the paragraph that cites them was red. A run continued on the two wrote those sections again and left the others as they were.

**Seen and left.** The title of every page gives up the company's name when one of them has no room for it (`_titles_fit_with_entity`), and nothing says so (F22). A bridge to the
right of column L is not read.

## Decisions

**One loop, one model, seventeen tools.** `runtime/loop.py` is the only place the model is asked, and `ai/client.py::_send` the only
place a provider's SDK is called. A test holds both.

**The model names its figures.** A paragraph cites refs (`{{AR:F15}}`) and Python prints the amount, the period and the direction. The
first product read free sentences and guessed which figure each meant (`ai/claims.py`, the claim verifier). That guesser was not
brought: only its arithmetic and number reading came, as `ai/figures.py`.

**A cause says where it is from.** `reason.status` is `databook` (with a note or pinned text as source) or `inference` (printed as
one). Python cannot tell whether a sentence states a cause, so the status is asked of the model and checked for a source.

**What is worth a paragraph is the agent's.** No materiality list, no forced lookup, no required refs. `leave_section` is how the
agent says no, with a reason the delivery lists.

**Python tells, the agent decides.** Where the renderer knows something the agent can act on, a tool says it: `list_accounts` names
the heading the deck prints and whether a breakdown table exists; the trial deck names the accounts in an overflowing slot with what
each holds.

**The delivery is Python's.** `ready`, `review_required` or `blocked`, from the report as it stands. No tool sets it and no sentence
moves it.

**Whose the tables are is a person's to say.** Where the workbook leaves it open, Python suggests and asks before anything is read. What is
certain is settled without a question. (The third scope review.)

**A conversation belongs to one reading of the workbook.** When the files, the company or the code are not what they were, it begins again.
Searching the old one for what may no longer be said would need to know what that is. (The same.)

**Opening for reading writes one log line.** `session_opened` goes to `events.jsonl` on every opening, read-only included. The report
(`session.json`) is not rewritten.

## Found while building, and what was done

- **The product could not start without the provider's SDK.** `ai/client.py` imported `openai` and `httpx` at the top, so a machine
  lacking either could not even run offline. The import now happens when a client is built, and a run on a real model says what to
  install.
- **`run_identity.code_revision()` asked git.** From a folder inside another repository git answers with that repository's commit. It
  now returns the package's own fingerprint, and a test keeps `git` out of the package.
- **A workbook saved again at the same path was read as a mix of old and new.** The frame and style caches were keyed by path alone.
  They are keyed by modification time and size as well.
- **The trial deck counted only an account's heading line.** An account of 261 characters was reported as 61, so the advice was aimed
  at the wrong accounts. Every paragraph under a heading is counted.
- **The trial deck always advised hiding a table.** It now speaks of tables only when one is drawn in the slot, and `list_accounts`,
  `write_section` and `preview_report` say whether an account has one.
- **An account the agent wrote was left out of the deck.** Found on a real databook: the renderer's test of "no period carries a
  balance" read False for an account with 29 non-zero component facts, because the frame's flags held one description, a remark the
  reader had taken for the only line. The trial deck then said the page "may be full", which was not the reason. The renderer no longer
  applies that test to an account the agent wrote (`keep_without_balance`).
- **`review` could not recognise the synthetic databook by its entity name**: a session started without naming the entity has none. It
  is recognised by its totals.
- **The package did not carry `.gitignore`.** Seen only when the gate ran from an unpacked copy: one test reads it. It ships now, so a
  copy put under version control elsewhere keeps `config.yml`, the template and `data/` out the same way.
- **A `config.yml` may have only a `deepseek` or `openai` block filled in**, which the page does not list (it lists what the first
  product's page lists). Such a block is reached by name from the command line; the page is unchanged.
- **Comments copied from the first product quote examples from real runs**, as the record of why a rule exists. Three of them
  carried more than the point needed and use placeholders here; the comments and the code are as they were (`dev/port_from_v1.py`
  names the files). Found by matching the text of the workbooks on this machine against every file an `add` of this folder would
  take. What still matches word for word is accounting vocabulary, dates and the examples the comments quote: figures and one
  working note, no name.

## Tried and taken back

- **Reading 低 or 高 off the order of the dates.** `d07c22b`, 2026-12-23, for the difference that named no direction. A clause that names the later date first can compare
  either way, and only reading the sentence tells which. The product prints no direction there since the review of e49c431.
- **Hide the tables first, then shorten.** The stand-in analyst was given two stages for an overflow: hide breakdown tables, look
  again, then shorten. On a book with no breakdown table the first stage changed nothing and the run used up its trial decks. It now
  shortens its own plain paragraphs, longest first, as far as the measurement asks, and leaves alone what something looked further for.
- **Shorten every account in the slot.** The first version of the stand-in's reaction cut all of them, which threw away the paragraphs
  the scripted analysts had researched. Only its own plain paragraphs are cut.
- **Telling the agent "this account will not be printed".** Considered for the account the renderer left out. It would have passed a
  misreading on as a fact: the evidence showed non-zero figures and the note would have said there was no balance. Dropped for the
  change above.
- **The packer's fold-back was left alone.** A nearly empty last slot is folded into the one before (`maximize_forward_fill`,
  `consolidate_trailing_near_empty_slot`), which can leave a slot at about 110%. The first product's packing history is long and its
  comments say what each rule cost to get right. The agent sees the overflow and shortens.

- **Streamlit's own following of a container's end.** Used first for the record of a run, by itself and by way of a chat message in the
  box. It pulls a reader back to the end (above). The style sheet does it now.
- **Every text "A - B" a title.** The first form of the entity rule (`6ee13de`). It broke the reading tools on real tabs, and where it did
  not break them it shut out what stood below a tenant's name or a lease term. Where the text stands decides now.
- **An equal total as proof of whose a table is.** Considered for the headings after a dash: a table that comes to the Financials would be
  the report's own whatever it is titled. A sister company's table can come to the same total, which is the reviewer's first finding. The
  figures were then asked only where no name settled the company, for all tables together. Since the third review they settle nothing: they
  make the suggestion, and the warning about a table that was left out.
- **The company with more than half of the tables that tie.** The first form of that rule. A synthetic workbook with five tables of one
  company and four of the other, all of them equal to the Financials, was settled for the five. The second form (at least half of a name's
  own tables, and more than three quarters of all that tie) lasted until the third review. No share of ties is proof.
- **Reading everything when few tables are titled, and saying so in the delivery.** The delivery comes after the model has been sent it.
- **Filling in a name for the person to check.** A caption asked for the check; the reviewer pressed Process Data without it, and so will
  others.
- **Choosing an account's table by the company in its title.** It took the small side table (above).

## Suggestions for the first product (not made there)

Found in code that was copied. The first product was not touched, and is gone since 2026-12-23: the list is kept
as the record.

1. `ai/client.py` imports `openai` and `httpx` at module level: a machine without `httpx` cannot start the app.
2. The workbook caches in `workbook/inspector.py` and `workbook/schedules.py` are keyed by path only.
3. A marked English sentence loses its colour when the renderer drops the full stop at the end of the commentary (`pptx/helpers.py`).
4. `dp_packing_report.txt` is written to whichever folder the app was started from.
5. `_has_significant_balance` can drop an account that has figures (the case above).
6. `workbook/schedules.py`, the reader of an account's second table, matches "total" against the label as written: a row "Total" is
   counted as a component and the table is turned away (`extract_presentation_detail_table`).
7. Beside a breakdown table the commentary over the caps of `_split_table_commentary` is dropped with nothing said, and the packer's
   refusal of a table that fits no slot is in the log only.
8. `_extend_continuation_in_place` joins a paragraph across a cut without the space the cut took.
9. `workbook/statements.py` reads the first statements on a sheet that holds two companies', and `pptx/gen_tables.py` takes the unit of the
   tables from the first rows of the sheet.
10. `workbook/supporting.py` takes a whole number of four digits for a year ("Seen and left" above).
11. The renderer's count of a slot's lines (`_compute_slot_used_lines`) and the inspector's (`content_units`) differ by a fraction of
   a line, and both are held against the same tolerance: a box can be set to shrink while the inspector's overflow flag is off. The
   inspector does flag the shrink on its own line (`AUTOFIT SHRINK`); whether the first product's delivery reads it was not looked at.

## Measurements, with the stand-in

| Run | Turns | Tool calls | Tokens (estimate) |
|---|---|---|---|
| synthetic databook, plain | 31 | 31 | about 200,000 |
| synthetic databook, scripted analysts (`docs/TRACE.md`) | 54 | 58 | about 648,000 |
| four real databooks, plain | 24 to 54 | 24 to 54 | about 163,000 to 1,022,000 |

Tool schemas (about 3,500 tokens per request) are not in these estimates.

## Next

1. The owner runs the same databook again on the company's machine, from the page, and sends back `review`'s text.
2. The reviewer runs the probes of the review of e49c431 again, and the databooks of the report of 2026-12-28 on this code.
3. From what the run measures: whether the room, the budget and the tokens a minute of 2026-12-23 are right for a real model.
4. The deck of 2026-12-23 exported a third time and opened in real PowerPoint: the heading over the empty half, the directions, where the lines break.
5. The owner's server: `check` there, one report from the page.
6. Acceptance E and F, as `docs/ACCEPTANCE.md` has them.
