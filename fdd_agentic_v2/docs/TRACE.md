# A run of the agent runtime, turn by turn

Written by `python -m tests.show_trace --markdown`. Free: no model was called.

The model's place is taken by the scripted analysts of `tests/analysts.py`, chained into one report over the synthetic databook (`fdd_agentic/demo/databook.py`: made-up figures, no client). They are not a model. Each chooses its next call from what the tools answered, by rules written for the tests. Everything else is the product as a real model meets it: `product.run_report`, the provider adapter, the tool registry and its permissions, the evidence ledger, the check on every paragraph, the session, the trial deck and the delivery decision. The trace therefore shows what the runtime does with an agent's decisions. It says nothing about how well a real model decides: that takes a finished run on one, and there is none yet.

A real run is read the same way: `python fdd_agent.py trace <session> --full`.

```text
FDD Agent 2.0.0a1   model: scripted:scripted-analysts   tool calls: native
run ended submitted: the agent handed the report over   54 turns, 58 tool calls, 0 unreadable replies

turn 1   Looking at the workbook and at what Python made of it.
   #1   book_map()
        -> ok  sheets: 16
   #2   list_accounts()
        -> ok  accounts: 13; financials_lines_with_no_tab: 3
turn 2   The tab 'Loans' is titled as the Financials line 'Long-term loans', which has no tab: proposing that reading.
   #3   propose_mapping(sheet='Loans', financials_line='Long-term loans', why="the tab's title names the line")
        -> ok  kept=True; sheet='Loans'; read_as='Long-term loans'; account='Long-term loans'; in_report=True; sections_added: 1
turn 3   Python kept the mapping: reading the new account.
   #4   get_account_evidence(account='Long-term loans')
        -> ok  account='Long-term loans'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 1; derived: 2; notes: 1
turn 4   Writing it.
   #5   write_section(section='Long-term loans', paragraphs: 1)
        -> ok  section='Long-term loans'; paragraphs: 1; characters=62; table='auto'
turn 5   'Lease schedule' is not read by Python and states no unit mark: reading it.
   #6   read_cells(sheet='Lease schedule', cells='A1:L40')
        -> ok  sheet='Lease schedule'; range='B1:H10'; rows: 8; columns='B-H (7)'; cut=''
turn 6   Its last total is 3,185,000: looking for the same amount among the accounts.
   #7   search_workbook(number=3185000.0, unit='yuan')
        -> ok  hits: 3; total=3; sheets_searched=15
turn 7   The amount is on 'OP' as Tenant deposits: reading that account.
   #8   get_account_evidence(account='OP')
        -> ok  account='OP'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 5; derived: 2; notes: 3
turn 8   Pinning the schedule's total against that line.
   #9   pin_evidence(sheet='Lease schedule', cells='H10', unit='yuan', period='2024-09-30', ties_to='OP:F24', label='Tenant deposits per the lease schedule', account='OP')
        -> ok  ref='X1'; where='Lease schedule!H10'; label='Tenant deposits per the lease schedule'; value_yuan=3185000.0; period='2024-09-30'; tie(to='OP:F24', to_id='d59fcfe33490', status='pass', difference_yuan=0.0); confi
turn 9   Writing the account with what the schedule confirms.
   #10  write_section(section='OP', paragraphs: 1)
        -> ok  section='OP'; paragraphs: 1; characters=145; table='auto'
turn 10  Reading AR.
   #11  get_account_evidence(account='AR')
        -> ok  account='AR'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 2; derived: 2; notes: 8
turn 11  The notes name things the lines do not show: reading the tab itself.
   #12  read_cells(sheet='AR', cells='A1:R40')
        -> ok  sheet='AR'; range='A1:P19'; rows: 17; columns='A-P (16)'; cut=''
turn 12  A table beside the schedule adds up to Third-party receivables: pinning it against that line.
   #13  pin_evidence(sheet='AR', cells='O14:O18', total=True, period='2024-09-30', ties_to='F15', label='Third-party receivables by counterparty', account='AR')
        -> ok  ref='X2'; where='AR!O14:O18'; label='Third-party receivables by counterparty'; value_yuan=4720000.0; rows_summed: 5; period='2024-09-30'; tie(to='AR:F15', to_id='1acb79c3d311', status='pass', difference_yuan=0.
turn 13  The table ties. Tenant Cedar carries a remark: pinning its balance and the remark.
   #14  pin_evidence(sheet='AR', cells='O14', period='2024-09-30', label='Tenant Cedar', account='AR')
        -> ok  ref='X3'; where='AR!O14'; label='Tenant Cedar'; value_yuan=1260000.0; period='2024-09-30'; confirmed_by: 3; cite_as='{{X3}}'
   #15  pin_evidence(sheet='AR', cells='P14', what='text', label='remark on Tenant Cedar', account='AR')
        -> ok  ref='X4'; where='AR!P14'; label='remark on Tenant Cedar'
turn 14  Writing AR.
   #16  write_section(section='AR', paragraphs: 2)
        -> ok  section='AR'; paragraphs: 2; characters=261; table='auto'
turn 15  Listing the accounts and reading the first.
   #17  list_accounts()
        -> ok  accounts: 13; financials_lines_with_no_tab: 2
   #18  get_account_evidence(account='AP')
        -> ok  account='AP'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 2; derived: 2; notes: 1
turn 16  Writing AP.
   #19  write_section(section='AP', paragraphs: 1)
        -> ok  section='AP'; paragraphs: 1; characters=61; table='auto'
turn 17  Writing the summary of the balance sheet.
   #20  write_section(section='summary:BS', paragraphs: 1)
        -> ok  section='summary:BS'; paragraphs: 1; characters=67
turn 18  Reading Financial expenses.
   #21  get_account_evidence(account='Financial expenses')
        -> ok  account='Financial expenses'; periods: 3; totals: 3; lines: 3; derived: 2; notes: 1
turn 19  A note of Financial expenses speaks of OP, which is already written: reading it again.
   #22  read_report(section='OP')
        -> ok  section='OP'; kind='account'; statement='BS'; paragraphs: 1; table='auto'
turn 20  And its evidence, for the lines the note concerns.
   #23  get_account_evidence(account='OP')
        -> ok  account='OP'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 5; derived: 2; notes: 3
turn 21  Adding what the note says to OP.
   #24  write_section(section='OP', mode='append', paragraphs: 1)
        -> ok  section='OP'; paragraphs: 2; characters=438; table='auto'
turn 22  The summary quoted that account: writing it again.
   #25  write_section(section='summary:BS', paragraphs: 1)
        -> ok  section='summary:BS'; paragraphs: 1; characters=151
turn 23  Writing Financial expenses.
   #26  write_section(section='Financial expenses', paragraphs: 2)
        -> ok  section='Financial expenses'; paragraphs: 2; characters=155; table='auto'
turn 24  Reading Cost.
   #27  get_account_evidence(account='Cost')
        -> ok  account='Cost'; periods: 3; totals: 3; lines: 4; derived: 2
turn 25  No note explains Repairs and maintenance: searching the workbook for it.
   #28  search_workbook(query='Repairs')
        -> ok  hits: 2; total=2; sheets_searched=15
turn 26  And for the size of the change (645).
   #29  search_workbook(number=645.0, unit='thousand')
        -> ok  hits: 2; total=2; sheets_searched=15
turn 27  The amount is on 'Capex plan' (Fire system upgrade): reading around it.
   #30  read_cells(sheet='Capex plan', row=5, around=4)
        -> ok  sheet='Capex plan'; range='B1:C8'; rows: 6; columns='B-C (2)'; cut=''
turn 28  The amount is on 'QoE' (Repairs above the normal level): reading around it.
   #31  read_cells(sheet='QoE', row=9, around=4)
        -> ok  sheet='QoE'; range='B5:G13'; rows: 8; columns='B-G (6)'; cut=''
turn 29  Nothing in the workbook says why: writing the figures and leaving the question open.
   #32  write_section(section='Cost', paragraphs: 1, open_items=["The databook gives no reason for the level of repairs and )
        -> ok  section='Cost'; paragraphs: 1; characters=186; table='auto'; open_items: 1
turn 30  Reading the report's sections.
   #33  read_report()
        -> ok  language='Eng'; sections: 15
turn 31  Cash: reading its evidence.
   #34  get_account_evidence(account='Cash')
        -> ok  account='Cash'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 2; derived: 2; notes: 1
turn 32  Cash: writing what the evidence supports.
   #35  write_section(section='Cash', paragraphs: 1)
        -> ok  section='Cash'; paragraphs: 1; characters=243; table='auto'
turn 33  OR: reading its evidence.
   #36  get_account_evidence(account='OR')
        -> ok  account='OR'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 3; derived: 2; notes: 2
turn 34  OR: writing what the evidence supports.
   #37  write_section(section='OR', paragraphs: 1)
        -> ok  section='OR'; paragraphs: 1; characters=232; table='auto'
turn 35  IP: reading its evidence.
   #38  get_account_evidence(account='IP')
        -> ok  account='IP'; statement='balance sheet (a balance at a date)'; periods: 3; totals: 3; lines: 2; derived: 2; notes: 1
turn 36  IP: writing what the evidence supports.
   #39  write_section(section='IP', paragraphs: 1)
        -> ok  section='IP'; paragraphs: 1; characters=138; table='auto'
turn 37  Sales: reading its evidence.
   #40  get_account_evidence(account='Sales')
        -> ok  account='Sales'; periods: 3; totals: 3; lines: 2; derived: 2
turn 38  Sales: writing what the evidence supports.
   #41  write_section(section='Sales', paragraphs: 1)
        -> ok  section='Sales'; paragraphs: 1; characters=279; table='auto'
turn 39  G&A expenses: reading its evidence.
   #42  get_account_evidence(account='G&A expenses')
        -> ok  account='G&A expenses'; periods: 3; totals: 3; lines: 3; derived: 2; notes: 1
turn 40  G&A expenses: writing what the evidence supports.
   #43  write_section(section='G&A expenses', paragraphs: 1)
        -> ok  section='G&A expenses'; paragraphs: 1; characters=248; table='auto'
turn 41  summary:IS: writing the band from the largest accounts.
   #44  write_section(section='summary:IS', paragraphs: 1)
        -> ok  section='summary:IS'; paragraphs: 1; characters=177
turn 42  __QoE__: reading its evidence.
   #45  get_account_evidence(account='__QoE__')
        -> ok  account='__QoE__'; periods: 3; totals: 3; lines: 3; supporting: 6; derived: 2; notes: 1; page_items: 2
turn 43  __QoE__: writing the band of the page.
   #46  write_section(section='__QoE__', paragraphs: 1)
        -> ok  section='__QoE__'; paragraphs: 1; characters=131
turn 44  __NAV__: reading its evidence.
   #47  get_account_evidence(account='__NAV__')
        -> ok  account='__NAV__'; statement='balance sheet (a balance at a date)'; periods: 1; totals: 1; lines: 2; supporting: 1; notes: 1; page_items: 2
turn 45  __NAV__: writing the band of the page.
   #48  write_section(section='__NAV__', paragraphs: 1)
        -> ok  section='__NAV__'; paragraphs: 1; characters=148
turn 46  Everything in scope is dealt with: measuring the layout.
   #49  preview_report()
        -> ok  slides=4; pages: 4; bridge_pages: 2; problems: 3
           LAYOUT_OVERFLOW: slide 1, slot single: the text is about 3 line(s) over the slot (111% full). Left like this the box is set to shrink its text to fit: the renderer asks PowerPoint for 87% of the font size, and PowerPoint prints the size it chooses, which can be smaller. In this slot: Cash 243 characters; AR 261 characters; OR 232 characters; IP 
           BRIDGE_ITEM_WITHOUT_REASON: the QoE page prints 'to be added' for 1 item(s) with no reason from the databook or from the report: Repairs above the normal level. Write the item's reason (role item) where the evidence supports one
           BRIDGE_ITEM_WITHOUT_REASON: the NAV page prints 'to be added' for 1 item(s) with no reason from the databook or from the report: Shareholder loan and accrued interest (debt-like). Write the item's reason (role item) where the evidence supports one
turn 47  The preview measured an overflow: keeping the first sentence of the longest plain accounts in that slot, as far as the measurement asks.
   #50  write_section(section='Cash', paragraphs: 1, table='hide')
        -> ok  section='Cash'; paragraphs: 1; characters=136; table='hide'
   #51  write_section(section='OR', paragraphs: 1, table='hide')
        -> ok  section='OR'; paragraphs: 1; characters=137; table='hide'
turn 48  Everything in scope is dealt with: measuring the layout.
   #52  preview_report()
        -> ok  slides=4; pages: 4; bridge_pages: 2; problems: 2
           BRIDGE_ITEM_WITHOUT_REASON: the QoE page prints 'to be added' for 1 item(s) with no reason from the databook or from the report: Repairs above the normal level. Write the item's reason (role item) where the evidence supports one
           BRIDGE_ITEM_WITHOUT_REASON: the NAV page prints 'to be added' for 1 item(s) with no reason from the databook or from the report: Shareholder loan and accrued interest (debt-like). Write the item's reason (role item) where the evidence supports one
turn 49  QoE: which items have no reason on the page.
   #53  get_account_evidence(account='QoE')
        -> ok  account='__QoE__'; periods: 3; totals: 3; lines: 3; supporting: 6; derived: 2; notes: 1; page_items: 2
turn 50  QoE: 1 item(s) with no remark in the databook; writing how they are read, as a reading.
   #54  write_section(section='QoE', mode='append', paragraphs: 1)
        -> ok  section='__QoE__'; paragraphs: 2; characters=209
turn 51  NAV: which items have no reason on the page.
   #55  get_account_evidence(account='NAV')
        -> ok  account='__NAV__'; statement='balance sheet (a balance at a date)'; periods: 1; totals: 1; lines: 2; supporting: 1; notes: 1; page_items: 2
turn 52  NAV: 1 item(s) with no remark in the databook; writing how they are read, as a reading.
   #56  write_section(section='NAV', mode='append', paragraphs: 1)
        -> ok  section='__NAV__'; paragraphs: 2; characters=226
turn 53  Everything in scope is dealt with: measuring the layout.
   #57  preview_report()
        -> ok  slides=4; pages: 4; bridge_pages: 2; problems: 0; verdict='no overflow and no overlap measured'
turn 54  Handing the report over.
   #58  submit_report(note='Written by the offline scripted analyst: the plainest paragraph )
        -> ok  accepted=True; status='review_required'; counts(blocked=0, review=2, info=2)

sections (paragraphs, open items): summary:BS 1/0, Cash 1/0, AR 2/0, OR 1/0, IP 1/0, AP 1/0, OP 2/0, Long-term loans 1/0, summary:IS 1/0, Sales 1/0, Cost 1/1, G&A expenses 1/0, Financial expenses 2/0, __QoE__ 2/0, __NAV__ 2/0
deck: 4 slides   delivery decided by Python: review_required
   2 x info:REASON_INFERRED
   1 x review:FROM_ANOTHER_SHEET
   1 x review:OFFLINE_DEMO_MODEL
   1 x review:OPEN_ITEM
   2 x review:SELECTION_UNMATCHED_FINANCIALS
   1 x review:STAND_IN_TEMPLATE
requests the loop made of its model: 54; their size added up: about 651,843 tokens (an estimate from the text: every request sends the conversation so far)
provider requests: 0 attempted, 0 sent
```
