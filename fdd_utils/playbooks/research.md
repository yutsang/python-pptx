# Looking for the explanation

The account's own table often does not say why. Places an explanation tends to be, and how to get there:

- Beside the table: remark columns to the right of the periods, a note under the total, a second table lower on the same tab. `read_cells` with a wide range shows them.
- Another tab: an ageing, a list of counterparties, a loan or lease schedule, a fixed asset roll-forward, a tax computation. `book_map` lists every visible tab with its title, including the ones Python did not read as an account. `search_workbook` finds a counterparty's name or an amount anywhere.
- Another account: the same counterparty on both sides, interest against the loan balance, depreciation against the asset, revenue against receivables. `get_account_evidence` on the other account; cite it as {{Other account:F3}}.
- The Financials: an adjustment column, a reclassification, a line with no tab of its own (`list_accounts` names those). If a tab plainly supports such a line, `propose_mapping` lets Python test it against the Financials.

When you find a figure you want to print, `pin_evidence` reads the cells again and files them. A figure is evidence for itself; it is not evidence for a cause. If the same amount appears in two places, say that it does. If you conclude something from it, that is an inference, and the paragraph says so.

Stop when further looking would not change what you write. Record what stays unexplained as an open item: what you looked for, where, and what is missing.
