# Development log

Where the work stands, what was decided and why, and what was tried and taken back. Read this first when picking the work up. Entries
about something that was tried and dropped stay here: the record is what stops the same attempt being made twice.

## State on 2026-12-21

Built from the first product at commit `94c7f03`, in this folder only. Nothing here is staged, committed or pushed, and no request has
been sent to a model provider. The owner decides each of those.

| Phase of the plan | State |
|---|---|
| 0 scaffold, copied layers, own paths, provenance | done |
| 1 provider adapter, registry, session, loop | done, under test |
| 2 report state, evidence ledger, handles, checks, delivery | done, under test |
| 3 workbook tools, template and layout tools, trial deck | done, under test |
| 4 page, command line, gate, package, documents, clean-folder run | done offline |
| acceptance E, F (a real model) and Windows | not started: needs a go-ahead and the company's machine |

To check the state, free:

```
python run_gate.py
python dev/port_from_v1.py --check
python fdd_agent.py demo
```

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

## The second scope review, 2026-12-22: recorded, not fixed

The same reviewer read `6ee13de` (fingerprint `801e37bfe0d8`): their five cases pass, the gate is 150 of 150, the playbook finding is
closed. They then found the following with synthetic fixtures. The owner's decision: write them down, try the product on a machine
first, fix afterwards. **Nothing below has been reproduced here yet**: each is the reviewer's finding with the place they name, to be
confirmed by a failing test before it is changed.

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

## Suggestions for the first product (not made there)

Found in code that was copied. The first product was not touched.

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
9. The renderer's count of a slot's lines (`_compute_slot_used_lines`) and the inspector's (`content_units`) differ by a fraction of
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

1. The owner tries the page on the company's machine with the synthetic databook and a real model, and sends back `review`'s text.
   (Acceptance E from the command line is the same run without the page: `python fdd_agent.py demo --model KEY`, then `review`.)
1a. The second scope review above: a failing test for each finding, then one judgement of visibility and entity scope.
2. From what E measures: `agent.budget` and `agent.context_tokens` for a real databook.
3. The company's machine: install from the zip, `check`, the page, a deck opened in real PowerPoint.
4. Acceptance F on a real databook, through the page.
