# The agent's tools

Seventeen local tools. Nothing here reaches the network: a tool reads the workbook, the report session or the template on this machine.
The list below is printed from the registry (`python -m fdd_utils tools --markdown`), so the descriptions are the ones the model is sent.

How a call is handled, whichever protocol the model speaks (native function calls, or the JSON action object for a gateway that refuses the
`tools` parameter):

1. The registry looks the tool up, checks the arguments against its schema and coerces what is safe to coerce.
2. A session open for reading is offered, and allowed, the `read` tools plus `preview_report` and `check_report`. Nothing with a write, and not `submit_report`.
3. The handler runs. A partial rewrite refuses a write outside the sections the person named (`OUT_OF_SCOPE`).
4. The result goes back into the conversation and one line goes into the session's trace and `events.jsonl`.

A refusal is an answer the model can act on: a code, a sentence, and what helps the next call be right.

| Code | When |
|---|---|
| `UNKNOWN_TOOL` | no tool of that name; the answer lists the names |
| `BAD_CALL` | the arguments could not be read as a JSON object |
| `BAD_ARGS` | a required argument is missing, or a value is not what the schema says |
| `READ_ONLY` | the session is open for reading and export only |
| `OUT_OF_SCOPE` | a partial rewrite, and the section is not one of those named |
| `NOT_WRITTEN` | at least one paragraph of a `write_section` cannot be held to the evidence; nothing was written, each paragraph says why |
| `COME_BACK_LATER` | the section's text was refused in turn after turn with nothing else done; it is open again when the other sections are dealt with |
| `TOOL_FAILED` | the tool broke; the answer says that the fault is the tool's and that the same call will fail again |
| `RESULT_TOO_LARGE` | the answer is over 24,000 characters; ask for less |

A call identical to an earlier one, with nothing changed in the session since, is answered "same as before" and points at the earlier
result. A turn that brings nothing new (such repeats, or only refusals) counts as stalled: after three, six and nine in a row
the loop takes them out of the model's view and says what was refused and why, after twelve the run goes on in a new conversation, or ends as
`no_progress` when the last new one brought no further section. A call that succeeds and is not such a repeat resets the count.

The refusals of the evidence ledger (`NOT_READ`, `STALE_REF`, `UNIT_UNKNOWN`, `PERIOD_CONFLICT`, `OTHER_ENTITY`, `HIDDEN_SHEET` and the rest)
and of the paragraph check are listed in `ARCHITECTURE.md`.

<!-- tools:begin -->
### `book_map`

*read*

The workbook's sheets: size, title, unit marks, whether Python reads each as the Financials, as an account, or not at all, and what of it is left out (another company's tables, rows and columns the sheet hides): no tool reads that.


### `read_cells`

*read*

Read cells of a visible sheet as they are: numbers and text, with the row numbers and cell addresses. Give `cells` (A1 range) or `row` (reads `around` rows each side). Use it for a schedule, a table or a note that the account evidence does not hold. `formulas: true` also gives the formula of each cell that has one (=Financials!C39, =SUM(D4:D6)): what a figure is made of and where it comes from. A row or a column the sheet hides is not read, nor another company's table; the answer says where there is one.

- `sheet` (string, required): sheet name, as book_map gives it
- `cells` (string): A1 range, e.g. A1:H40
- `row` (integer): 1-based row to read around
- `around` (integer): rows each side of `row` (default 8)
- `max_cells` (integer): cell limit, default 400
- `formulas` (boolean): also return the cells' formulas

### `search_workbook`

*read*

Find cells of the visible workbook by words (every word must be in the cell) or by a number (matched at the cell's own scale). For a note, a counterparty, an amount seen elsewhere. Cells the report may not read (see book_map) are not found.

- `query` (string): words to find
- `number` (number): an amount to find
- `unit` (string yuan/thousand/wan): the unit `number` is written in
- `sheet` (string): search one sheet only
- `include_financials` (boolean): also search the Financials sheets (left out by default)
- `max_hits` (integer): default 20

### `list_accounts`

*read*

Every account Python read: statement, latest total, how many lines and notes it holds, whether it is in the report, whether its section is written and whether the renderer has a breakdown table for it. Also the Financials lines no tab was matched to.


### `get_account_evidence`

*read*

The evidence of one account (or of a bridge page: QoE, NAV): totals by period, lines largest first (paged), supporting figures, ready-made movements, the databook's notes and remarks, and what does not tie. Every figure and note has a ref; a ref shown here can be cited.

- `account` (string, required): account name as list_accounts gives it
- `lines` (integer): lines per page (default 20, at most 60)
- `offset` (integer): skip this many lines (paging)
- `find` (string): only lines whose name holds these words

### `compute`

*write*

Arithmetic Python does and files as a ref (C#) you can print: movement (earlier, later), difference (a, b), sum (two or more), share (part, whole), ratio (numerator, denominator), annualized (one part-year flow). Refs are written F3, or Account:F3 for another account.

- `kind` (string movement/difference/sum/share/ratio/annualized, required): what to compute
- `refs` (array, required): the refs, in the order the kind needs
- `account` (string): the account a bare ref (F3) belongs to; not needed when every ref names its account

### `pin_evidence`

*write*

Make cells you read citable. Python reads the cells again itself and files them as X#. A figure: one cell, or `total: true` for the sum of one column or row; say the unit when the sheet states none, the period when it has one, and `ties_to` a ref it should equal (a tie confirms the unit and the period, for these cells and for cells inside the same range). A text (`what: text`): a note or remark, citable as the source of a reason.

- `sheet` (string, required): sheet name
- `cells` (string, required): A1 cell or range
- `what` (string figure/text): figure (default) or text
- `label` (string): what these cells are, in your words (kept with the pin)
- `period` (string): YYYY-MM-DD: the balance date, or the last day of the period
- `unit` (string yuan/thousand/wan/million): the unit the cells are in
- `measure` (string money/number/percent/percent_fraction): money (default), number (a count, days, an area), percent (cell reads 93.5) or percent_fraction (cell reads 0.935)
- `total` (boolean): pin the sum of the range
- `ties_to` (string): a ref this figure should equal, e.g. OP:F7
- `account` (string): the account this evidence is for (its periods are labelled that account's way)

### `propose_mapping`

*write*

Tell Python that a tab it did not match is the schedule of a Financials line. Python reads the workbook again with that reading and keeps it only if the tab then ties to the Financials; the account then has evidence of its own and, when it ties, a section in the report.

- `sheet` (string, required): the tab
- `financials_line` (string, required): the Financials line it supports, as the Financials writes it
- `why` (string): what makes you read it so

### `read_report`

*read*

The report as it stands: every section and its state, or one section in full (what each paragraph prints, how it was written, its marks, the person's remarks, open items).

- `section` (string): one section: an account, summary:BS, summary:IS, QoE or NAV
- `paragraph` (string): one paragraph of it, by its id
- `offset` (integer): skip this many characters of the paragraph (paging)

### `write_section`

*write*

Write a section (it replaces what the agent wrote there before; mode append adds). Figures are handles: {{F3}} the amount, {{F3|period}} its period, {{AR:F3}} another account's, {{C1|up}} / {{C1|down}} a movement whose direction you state, {{C1|pct,up}} its percentage, {{C1|base}} the date it is measured from, {{C2}} a share, {{F3|name}} the name the databook gives the line (a line, and another account, is named this way next to its figure). Python prints them, checks every paragraph and answers with the printed text and its marks; if any paragraph is refused nothing is written and the answer says why. A paragraph that gives a cause carries `reason`. `table`: show or hide the account's breakdown table (list_accounts says which accounts have one). `open_items`: what the databook leaves unanswered, for the person who reviews.

- `section` (string, required): an account, summary:BS, summary:IS, QoE or NAV
- `paragraphs` (array)
- `mode` (string replace/append)
- `table` (string auto/show/hide)
- `open_items` (array)

### `edit_paragraph`

*write*

Change or delete one paragraph of a section, leaving the others as they are.

- `section` (string, required)
- `paragraph` (string, required): the paragraph's id (p1, p2 ...)
- `text` (string)
- `reason` (object): only when the paragraph says WHY something is so
- `delete` (boolean)

### `leave_section`

*write*

Decide that a section gets no commentary, with the reason (for instance a balance too small to matter). The decision is recorded and shown to the reviewer; the statement's table still shows the account.

- `section` (string, required)
- `why` (string, required)

### `read_template`

*read*

The template the deck is drawn on: its pages, the commentary slots of each with the lines and characters they hold, and how accounts, tables and the QoE/NAV pages are placed.


### `preview_report`

*control*

Render a trial deck of the report as it stands and measure it: how full every slot is, where each account landed, which tables were drawn, and every overflow or overlap. Use it to decide what to shorten, which table to hide or show, and whether the pages work.


### `check_report`

*control*

The delivery check, on request: what would be blocked, what a person would have to review, what is recorded, and the state of every section.


### `submit_report`

*control, hands the report over*

Hand the report over. If something is still in your hands (a section not dealt with, a paragraph that no longer holds, a layout problem) the answer lists it and the report stays open; `leave_open: true` hands it over as it is. Python then decides the delivery status.

- `note` (string): what you did, what you could not establish, what a reviewer should look at first
- `leave_open` (boolean)

### `read_playbook`

*read*

Guidance to read when you want it: the house style, how the team writes an account, the summary, the QoE and NAV pages, the layout, tracing a figure across tabs. No name lists them; `account:<account>` gives the team's reference sentences for one account.

- `name` (string)
<!-- tools:end -->
