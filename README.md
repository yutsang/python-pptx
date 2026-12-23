# FDD Agent

One agent writes a financial due diligence report from an Excel databook: the balance sheet and income statement commentary, the summary
bands, and the QoE and NAV pages. It reads the workbook through local tools, decides what to look into and what to write, sees a trial deck
measured against the template, and hands the report over. Python holds every figure, the Financials tie-out, the evidence behind each
sentence, the template and the delivery decision.

The product is the folder `fdd_utils/` and the file `fdd_app.py`. Copied together to any place, they run there. Everything a machine keeps
to itself (its settings, the company's template, the reports made on it) stands inside `fdd_utils/` too.

This repository is public. Workbooks, decks, templates, settings and run output stay out of it (`ad-hoc/workbench/privacy_check.py`).

## Install

Python 3.9 or later (the company's machine has 3.13). Where `fdd_app.py` is:

```
python -m pip install -r fdd_utils/requirements.txt
python -m fdd_utils check
```

`check` prints the versions it found, imports every module, and says which models are ready, whether a template is there, and where the
data goes. It calls no model. It ends with `check passed`.

## Try it with no key and no workbook

```
python -m fdd_utils demo
```

A made-up databook is written up by a scripted stand-in (no model is called) and the deck lands in `fdd_utils/data/output/`. The delivery says what it
is (`OFFLINE_DEMO_MODEL`, `STAND_IN_TEMPLATE`): the run shows that the install works, it is not a report.

## Start the page

```
python -m streamlit run fdd_app.py
```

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
opened again, finds it. A report whose address is lost is reached from the command line (`python -m fdd_utils sessions`, then `export`,
`continue` or `review`).

### Trying the page, and reading the run back

```
python -m fdd_utils check
python -m fdd_utils demo-databook demo-databook.xlsx
python -m streamlit run fdd_app.py
python -m fdd_utils review
```

`check` says what is missing before anything is tried. `demo-databook` writes the made-up workbook to upload (its figures are invented,
so a run on it sends nothing of a client's to a provider). After a run on the page, `review` reads the session saved last: nothing to
fill in, no model call. It prints the code and the machine, what stopped the run or the page if something did (with the end of the
traceback), the model the provider says answered, tokens, tools, refusals, what each section cites, the trial decks and the delivery. The
same lines are written to `fdd_utils/data/output/review-SESSION.txt` in UTF-8, which is the file to send to whoever is looking at the run. An error
the page showed is kept in `fdd_utils/data/logs/page_errors.jsonl`, so it is in the review after the page has moved on.

## A machine's own files

Two private files are never in the package and never in git. Put them in place once; an update of the code leaves them alone.

| File | What it is | Without it |
|---|---|---|
| `fdd_utils/config.yml` | the model gateway: address, key, model ids | only the offline stand-in can run |
| `fdd_utils/template.pptx` | the company's deck template | decks are drawn on a plain stand-in and say so |

Start `config.yml` from `fdd_utils/config.example.yml`. The first product's `config.yml` can stay as it is: the provider blocks (`dashscope`,
`workbench`, `local`) have the same keys, and what else it holds is not read.

`check` then lists each model as `ready` and says `template ... (found)`.

### Where the first product is, or 2.0 in its own folder

Until 2026-12-23 `fdd_utils/` held another product, and this one stood in `fdd_agentic_v2/`. Windows (cmd), in the folder that holds both, before the new
files are put there:

```
ren fdd_utils zz_fdd_utils
```

Then put the new `fdd_utils` and `fdd_app.py` in, and give it what the machine had (`move` takes the reports made so far along; they open as before):

```
copy fdd_agentic_v2\config.yml fdd_utils\config.yml
copy fdd_agentic_v2\templates\template.pptx fdd_utils\template.pptx
move fdd_agentic_v2\data fdd_utils\data
python -m fdd_utils check
```

## On a server

On a machine where it runs:

```
python make_deploy_package.py
```

`fdd_deploy.zip` then holds what the server needs: `fdd_app.py` and `fdd_utils/` with this machine's `config.yml` and `template.pptx`, so it carries the API key.
The reports and workbooks of this machine are not in it. Unpack it on the server, install `fdd_utils/requirements.txt` the first time, and start the page there:

```
python -m streamlit run fdd_app.py --server.headless true
```

`--server.headless true` keeps Streamlit from opening a browser and from asking for an e-mail address the first time, which would hold up a start with nobody
at the keyboard. An update is the same: unpack the new zip over the old one (the server's `fdd_utils/data/` stays) and start the page again.

**A server whose packages are shared.** Where its `lxml` was made for another Python, no workbook can be read and no deck written. The zip
brings one for Windows and Python 3.9 to 3.14, in `fdd_utils/data/packages/`. Only this product uses it, and only while the server's own does not load. On any
other server the page and `python -m fdd_utils check` say what is wrong, with the command that installs a copy there.

**Usage and logs.** Whoever can rarely reach the server gets both from the page. `python -m fdd_utils admin-code`, on your own machine, prints a code that is
good for the day. Save it as a `.txt` and upload it on the page in place of a databook: there are two downloads, the usage (tokens by report and by day)
and the logs with the sessions of the last thirty days. They hold client figures. The code is made from the API keys in `config.yml`, so it works while both
machines have the same ones; `admin.unlock_secret` sets a word of your own in their place.

What to know before others use it (`fdd_utils/docs/LIMITS.md`, "A server"): there is no login, `data/` is never emptied by itself, and all the reports that run
at once share one number of tokens a minute.

## From the command line

| Command | What it does | Cost |
|---|---|---|
| `python -m fdd_utils check` | the folder, the packages, the models, the template | free |
| `python -m fdd_utils admin-code` | the code of the day for the usage and the logs of a server ("On a server") | free |
| `python -m fdd_utils models` | the models `config.yml` offers | free |
| `python -m fdd_utils inspect BOOK.xlsx` | entities, Financials sheets and language of a workbook, and the names its tables are titled with | free |
| `python -m fdd_utils run BOOK.xlsx --entity "NAME"` | the agent writes the report, the deck is exported | a paid run on the chosen model |
| `python -m fdd_utils continue SESSION` | goes on with a stopped session | paid |
| `python -m fdd_utils continue SESSION --sections AR,OP --instructions "..."` | rewrites only those sections | paid, smaller |
| `python -m fdd_utils export SESSION` | the deck of a session as it stands | free |
| `python -m fdd_utils sessions` | the saved sessions | free |
| `python -m fdd_utils trace SESSION` | every tool call of a session, in order | free |
| `python -m fdd_utils review` | what the last run did (or `review SESSION`): the code and the machine, what stopped it, the model that answered, tokens, tools, refusals, cites, trial decks. Also saved as `fdd_utils/data/output/review-SESSION.txt` | free |
| `python -m fdd_utils remark SESSION SECTION "text"` | a person's remark, kept with the report | free |
| `python -m fdd_utils tools` | the agent's tools, as the registry holds them | free |
| `python -m fdd_utils demo` | the made-up databook, written by the stand-in | free |
| `python -m fdd_utils demo --model KEY` | the made-up databook, written by a real model: the first trial (`fdd_utils/docs/ACCEPTANCE.md`, E) | paid, small |
| `python -m fdd_utils demo-databook OUT.xlsx` | the made-up databook alone, to upload on the page | free |
| `python -m fdd_utils.inspect_pptx DECK.pptx` | a deck's slots, tables and fill, by font metrics | free |

`run` takes `--model`, `--language Eng|Chn`, `--own NAME` (once for each name whose tables are this report's, or `--own none`; the run says
when it needs it), `--sheet`, `--financials-from` and `--financials-sheet` (a roll-up workbook that holds the Financials), `--no-bridges`,
`--instructions`, `--template`, `--out` and `--max-calls`. One model writes a whole report. A model that is not configured is refused; the
run is never sent to another one. `models` also lists a filled-in `deepseek` or `openai` block, which the page does not offer:
`--model deepseek` reaches it.

`FDD_AGENTIC_OFFLINE=1` in the environment makes it impossible to reach a provider: an attempt is counted and refused before anything is sent.

The package holds a folder called `pptx`, so its files are run as modules (`python -m fdd_utils...`), never by their path.

## Where things are

```
fdd_app.py                      the page's entry
fdd_utils/                      the product
  runtime/                      the loop, the provider adapter, the tool registry, the budget, the context
  tools/                        the 17 tools the agent calls
  report/                       the session, the evidence ledger, the handles, the checks, the deck and the delivery
  sources/ workbook/ ai/ pptx/  reading the workbook, the evidence contracts, the renderer
  ui/                           the page, its look and its settings
  playbooks/                    guidance the agent reads when it wants to
  docs/                         architecture, tools, acceptance, limits, a run's trace, the log of the work
  config.example.yml            the settings, with no key
  requirements.txt              what it installs
  files.json                    the files of this version

  config.yml  template.pptx     private, per machine          (not in git, not in the package)
  data/                         made on first use: sessions, output, uploads, logs     (not in git, not in the package)

tests/  run_gate.py             the offline gate
make_deploy_package.py          the zip for your server, with your settings and template in it
make_package.py                 the zip with nothing private in it
clean_up.py                     leaves the product in a folder and nothing else
ad-hoc/                         probes for a workbook, a deck or a font, and the two checks before a commit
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
PowerPoint can show, is in `fdd_utils/docs/ACCEPTANCE.md` and `fdd_utils/docs/LIMITS.md`.

## The package

```
python make_package.py
```

Writes `dist/fdd-agent-<version>-<code>.zip`, which holds `fdd_app.py` and `fdd_utils/`, and prints its sha256. A `config.yml`, a template, a workbook, a
deck, a session or a string shaped like a key among the chosen files stops the build. After a file of the package was added or taken away, `python make_package.py
--record` writes `fdd_utils/files.json` again.

To update a machine, replace the code, keep `config.yml`, `template.pptx` and `data/` in `fdd_utils/`, and start the page again: it does not
notice by itself that its code has changed. A new copy laid over the old one leaves the files the new one no longer has. Nothing uses them,
but the code's fingerprint is another with them there: `python -m fdd_utils check` names them, to be deleted.

## Verified on

On 2026-12-22 and 23, all on macOS, offline. Every push also runs the gate on Ubuntu and Windows (`.github/workflows/gate.yml`):

| Python | Installed by | pandas | Streamlit | openai | httpx | Gate |
|---|---|---|---|---|---|---|
| 3.13.18 | the development environment | 3.1.0 | 1.66.1 | 3.45.0 | 0.28.1 | passed |
| 3.13.18 | a new environment, with the versions of the company's machine | 3.0.5 | 1.68.0 | 3.74.1 | 0.29.0 | passed |
| 3.9.6 | a new environment, `pip install -r fdd_utils/requirements.txt` | 2.3.3 | 1.50.0 | 2.48.0 | 0.28.1 | passed, 2 page tests skipped |

On Python 3.9 pip installs a Streamlit whose test harness cannot upload a file, so the two page tests that upload are skipped there. The
other packages in every row: openpyxl 3.1.5, python-pptx 1.0.2, jieba 0.42.1, PyYAML 6.0.3 or 6.0.5, lxml 6.1.3 or 6.2.1, pillow 11.3.0 or
13.0.0. The lower bounds in `fdd_utils/requirements.txt` were not tried one by one. On the company's Windows machine three whole reports were written by a real model,
and one deck was looked at in PowerPoint: `fdd_utils/docs/LIMITS.md`.
