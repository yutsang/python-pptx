# The QoE and NAV pages

When the task asks for them and the workbook holds the tables, each gets a page: the databook's own table (drawn by Python, with the databook's formatting), a band beside the title, and a box that lists the adjustment items.

- The band (role `band`): what the page concludes. For QoE, reported and adjusted EBITDA for the periods and what the adjustments are; for NAV, reported net assets, the adjusted figure and the other considerations. Up to three sentences.
- Each item of the table is listed in the box with the databook's own remark when it has one. Where it has none, the page says the reason is to be added, unless you write it: a paragraph with role `item` and the item's name. Say where the reason comes from (reason.status databook with the text cited, or inference). Where the item has a remark, your paragraph is printed right behind it: write what the remark does not say. `close_to_the_remark` in the answer shows words of yours that are nearly the remark's.
- The amount of an item often appears elsewhere in the workbook (an ageing table, a fee schedule, a loan table). Finding it there shows where the figure comes from; it does not by itself say why management adjusted for it. Say what you found.
- Paragraphs with role `body` open the box, before the items. The NAV page has an opening sentence that Python writes from the table when you write none.
- An adjustment's sign and period are the table's. Do not net items or re-derive the adjusted total: cite it.
