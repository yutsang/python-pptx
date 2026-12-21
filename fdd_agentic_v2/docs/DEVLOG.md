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

## Measurements, with the stand-in

| Run | Turns | Tool calls | Tokens (estimate) |
|---|---|---|---|
| synthetic databook, plain | 31 | 31 | about 200,000 |
| synthetic databook, scripted analysts (`docs/TRACE.md`) | 54 | 58 | about 622,000 |
| four real databooks, plain | 24 to 54 | 24 to 54 | about 163,000 to 1,022,000 |

Tool schemas (about 3,500 tokens per request) are not in these estimates.

## Next

1. The owner's go-ahead for acceptance E: `python fdd_agent.py demo --model KEY`, then `review`. One run, the synthetic databook.
2. From what E measures: `agent.budget` and `agent.context_tokens` for a real databook.
3. The company's machine: install from the zip, `check`, the page, a deck opened in real PowerPoint.
4. Acceptance F on a real databook, through the page.
