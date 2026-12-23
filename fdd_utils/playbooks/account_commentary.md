# Writing an account

A shape that usually works; change it when the account calls for something else.

1. The balance (or the amount for the period) at the latest date, and how it moved from the comparative.
2. What it is made of: the lines that carry the balance, the counterparties or items behind them when the databook lists them. Two or three lines usually say more than a list of ten.
3. What explains the level or the movement: a remark beside the table, a supporting schedule on the same tab or another one (ageing, a loan table, a lease schedule, a fixed asset roll-forward), another account that moves with it (a receivable and revenue, a loan and interest expense, a payable and construction in progress).
4. What a buyer should know: an old or disputed balance, a related party, a provision that looks thin against the ageing, a term that expires, a figure the databook cannot support. If the databook does not say, record an open item.

Things that help:
- `get_account_evidence` gives the account's own table, its notes and remarks, and ready-made movements. `read_playbook account:<name>` shows the kind of paragraph the team writes for that account.
- A schedule that the evidence does not hold is still in the workbook: `book_map`, `search_workbook`, `read_cells`, then `pin_evidence` for what you want to print. Pin against something it should tie to (`ties_to`) when you can: a tie confirms the unit.
- A share, a ratio, a sum of some lines, a difference between two accounts: `compute`.
- Small or unchanged accounts: one sentence is a complete commentary. An account with nothing to say can be left (`leave_section`) with the reason.
- Where the tab's detail does not add up to its total, or the account does not tie to the Financials, the evidence says so. State the Financials figure and treat the detail with care; Python marks those sentences for the reviewer.
