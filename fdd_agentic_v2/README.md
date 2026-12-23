# FDD Agent 2.0

One agent writes a financial due diligence report from an Excel databook: the balance sheet and income statement commentary, the summary
bands, and the QoE and NAV pages. It reads the workbook through local tools, decides what to look into and what to write, sees a trial deck
measured against the template, and hands the report over. Python holds every figure, the Financials tie-out, the evidence behind each
sentence, the template and the delivery decision.

This folder is a product of its own. It does not import or need the first product (`fdd_utils/`, the `fdd_app.py` and `fdd_agent.py` beside
this folder): it can be copied anywhere and run there. What was copied from the first product, and what was changed, is in
`docs/PROVENANCE.json`.

## Install

Python 3.9 or later (the company's machine has 3.13). From this folder:

```
python -m pip install -r requirements.txt
python fdd_agent.py check
```

`check` prints the versions it found, imports every module, and says which models are ready, whether a template is there, and where the
data goes. It calls no model. It ends with `check passed`.

## Try it with no key and no workbook

```
python fdd_agent.py demo
```

A made-up databook is written up by a scripted stand-in (no model is called) and the deck lands in `data/output/`. The delivery says what it
is (`OFFLINE_DEMO_MODEL`, `STAND_IN_TEMPLATE`): the run shows that the install works, it is not a report.

## Start the page

```
python -m streamlit run fdd_app.py
```

Windows: double-click `start_app.bat`. macOS: double-click `start_app.command`. Both run the line above in this folder.

Upload a databook, check the entity and the Financials sheet, choose the model, the language and "inc NAV&QoE", press Process Data.

When the workbook's tables are titled with more than one name, or with a name that is not the entity's, the page asks "Whose tables are
this report's?" and reads nothing before it is answered. Choose the company, and every heading that is no company but stands over its
tables (a bank, a phase, an ageing). The tables of a name you do not choose are not read.

The work then goes on behind the page, which shows its record as it grows: what the LLM says and every step taken for it, each tagged
`LLM` or `CODE`, with the time it took and how it came out. A step opens to what was asked and what was answered, and the record scrolls,
so an earlier step can be read while the run goes on. The bar over it says how many sections are done. Stop ends the run after the step it is
in, and what is written stays.

A service that limits requests (error 429) is waited for: the record says so, and counts down to the next try. After ten minutes of refusals
the run stops with what it has, and Continue goes on from there.

Afterwards a section is chosen in the row over its text, and the page has the Financials, the supporting tabs, the commentary with its marks, the NAV
and QoE pages, the review list, the run's record, remarks, a rewrite of chosen sections, and Download.

The page shows the report it is working on and lists no other. Its address holds a key of that report: a refresh, or the same address
opened again, finds it. A report whose address is lost is reached from the command line (`python fdd_agent.py sessions`, then `export`,
`continue` or `review`).

### Trying the page, and reading the run back

```
python fdd_agent.py check
python fdd_agent.py demo-databook demo-databook.xlsx
python -m streamlit run fdd_app.py
python fdd_agent.py review
```

`check` says what is missing before anything is tried. `demo-databook` writes the made-up workbook to upload (its figures are invented,
so a run on it sends nothing of a client's to a provider). After a run on the page, `review` reads the session saved last: nothing to
fill in, no model call. It prints the code and the machine, what stopped the run or the page if something did (with the end of the
traceback), the model the provider says answered, tokens, tools, refusals, what each section cites, the trial decks and the delivery. The
same lines are written to `data/output/review-SESSION.txt` in UTF-8, which is the file to send to whoever is looking at the run. An error
the page showed is kept in `data/logs/page_errors.jsonl`, so it is in the review after the page has moved on.

## First time on a machine

Two private files are never in the package and never in git. Put them in place once; an update of the code leaves them alone.

| File | What it is | Without it |
|---|---|---|
| `config.yml` | the model gateway: address, key, model ids | only the offline stand-in can run |
| `templates/template.pptx` | the company's deck template | decks are drawn on a plain stand-in and say so |

Start `config.yml` from `config.example.yml`. The provider blocks (`dashscope`, `workbench`, `local`) have the same keys as the first
product's `fdd_utils/config.yml`, so on a machine that already runs the first product both files can be copied from it.

Windows (cmd), with this folder inside the first product's folder:

```
copy ..\fdd_utils\config.yml config.yml
copy ..\fdd_utils\template.pptx templates\template.pptx
python fdd_agent.py check
```

macOS:

```
cp ../fdd_utils/config.yml config.yml
cp ../fdd_utils/template.pptx templates/template.pptx
python fdd_agent.py check
```

`check` then lists each model as `ready` and says `template ... (found)`.

## From the command line

| Command | What it does | Cost |
|---|---|---|
| `python fdd_agent.py check` | the folder, the packages, the models, the template | free |
| `python fdd_agent.py models` | the models `config.yml` offers | free |
| `python fdd_agent.py inspect BOOK.xlsx` | entities, Financials sheets and language of a workbook, and the names its tables are titled with | free |
| `python fdd_agent.py run BOOK.xlsx --entity "NAME"` | the agent writes the report, the deck is exported | a paid run on the chosen model |
| `python fdd_agent.py continue SESSION` | goes on with a stopped session | paid |
| `python fdd_agent.py continue SESSION --sections AR,OP --instructions "..."` | rewrites only those sections | paid, smaller |
| `python fdd_agent.py export SESSION` | the deck of a session as it stands | free |
| `python fdd_agent.py sessions` | the saved sessions | free |
| `python fdd_agent.py trace SESSION` | every tool call of a session, in order | free |
| `python fdd_agent.py review` | what the last run did (or `review SESSION`): the code and the machine, what stopped it, the model that answered, tokens, tools, refusals, cites, trial decks. Also saved as `data/output/review-SESSION.txt` | free |
| `python fdd_agent.py remark SESSION SECTION "text"` | a person's remark, kept with the report | free |
| `python fdd_agent.py tools` | the agent's tools, as the registry holds them | free |
| `python fdd_agent.py demo` | the made-up databook, written by the stand-in | free |
| `python fdd_agent.py demo --model KEY` | the made-up databook, written by a real model: the first trial (`docs/ACCEPTANCE.md`, E) | paid, small |
| `python fdd_agent.py demo-databook OUT.xlsx` | the made-up databook alone, to upload on the page | free |
| `python -m fdd_agentic.inspect_pptx DECK.pptx` | a deck's slots, tables and fill, by font metrics | free |

`run` takes `--model`, `--language Eng|Chn`, `--own NAME` (once for each name whose tables are this report's, or `--own none`; the run says
when it needs it), `--sheet`, `--financials-from` and `--financials-sheet` (a roll-up workbook that holds the Financials), `--no-bridges`,
`--instructions`, `--template`, `--out` and `--max-calls`. One model writes a whole report. A model that is not configured is refused; the
run is never sent to another one. `models` also lists a filled-in `deepseek` or `openai` block, which the page does not offer:
`--model deepseek` reaches it.

`FDD_AGENTIC_OFFLINE=1` in the environment makes it impossible to reach a provider: an attempt is counted and refused before anything is sent.

## Where things are

```
fdd_app.py  fdd_agent.py        the two entries
fdd_agentic/                    the package
  runtime/                      the loop, the provider adapter, the tool registry, the budget, the context
  tools/                        the 17 tools the agent calls
  report/                       the session, the evidence ledger, the handles, the checks, the deck and the delivery
  sources/ workbook/ ai/ pptx/  reading the workbook, the evidence contracts, the renderer (copied layers)
  ui/                           the page
  playbooks/                    guidance the agent reads when it wants to
config.example.yml              the settings, with no key
.streamlit/config.toml          the page's colours and font, and the server's settings
templates/README.md             where the company template goes
tests/  run_gate.py             the offline gate
make_package.py                 the deployable zip
docs/                           architecture, tools, acceptance, limits, a run's trace, provenance

config.yml                      private, per machine          (not in git, not in the package)
templates/template.pptx         private, per machine          (not in git, not in the package)
data/sessions  output  uploads  logs    made on first use     (not in git, not in the package)
```

`data/` holds client figures: sessions, uploaded workbooks, decks with their `.delivery.json` and `.lineage.json`, and the usage ledger.
`FDD_AGENTIC_DATA`, `FDD_AGENTIC_CONFIG`, `FDD_AGENTIC_TEMPLATE` and `FDD_AGENTIC_HOME` move a location for one process.

## The offline gate

```
python run_gate.py
```

Free, about a minute on a machine with twelve processors, with a progress bar (`--jobs N` sets how many tests run at once). Every test
runs with the offline switch on, away from this machine's `config.yml` and template.
It ends with `GATE PASSED` and `provider requests sent: 0`. What it covers, and what only a real model, the company's template and real
PowerPoint can show, is in `docs/ACCEPTANCE.md` and `docs/LIMITS.md`.

## The package

```
python make_package.py
```

Writes `dist/fdd-agent-<version>-<code>.zip` and prints its sha256. What goes in is a list (the entries, the package, the tests, the docs,
`requirements.txt`, `config.example.yml`); a `config.yml`, a template, a workbook, a deck, a session or a string shaped like a key among the
chosen files stops the build. On the other machine: unpack it, install, add the two private files, `python fdd_agent.py check`.

To update a machine, replace the code, keep `config.yml`, `templates/template.pptx` and `data/`, and start the page again: it does not
notice by itself that its code has changed. A new copy laid over the old one leaves the files the new one no longer has. Nothing uses them,
but the code's fingerprint is another with them there: `python fdd_agent.py check` names them, to be deleted.

## Verified on

All on macOS, offline, with the gate run from a copy of the package unpacked outside the repository:

| Python | Installed by | pandas | Streamlit | openai | httpx | Gate |
|---|---|---|---|---|---|---|
| 3.13.18 | the development environment | 3.1.0 | 1.66.1 | 3.45.0 | 0.28.1 | passed |
| 3.13.18 | a new environment, with the versions of the company's machine | 3.0.5 | 1.68.0 | 3.74.1 | 0.29.0 | passed |
| 3.9.6 | a new environment, `pip install -r requirements.txt` | 2.3.3 | 1.50.0 | 2.48.0 | 0.28.1 | passed, 2 page tests skipped |

On Python 3.9 pip installs a Streamlit whose test harness cannot upload a file, so the two page tests that upload are skipped there. The
other packages in every row: openpyxl 3.1.5, python-pptx 1.0.2, jieba 0.42.1, PyYAML 6.0.3 or 6.0.5, lxml 6.1.3 or 6.2.1, pillow 11.3.0 or
13.0.0. The lower bounds in `requirements.txt` are the first product's, but for Streamlit's on Python 3.9, and were not tried one by one. On
Windows the check and the page have run; a whole report by a real model has been written there twice; a deck opened in real PowerPoint is still to be seen:
`docs/LIMITS.md`.
