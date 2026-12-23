# Pages and room

The deck is drawn on the company template by Python: masters, fonts, native tables and the packing of commentary into slots are fixed. What you decide is what is said, how long, and which breakdown tables appear.

- `read_template` tells you the pages, the commentary slots of each and roughly how many lines and characters a slot holds in the report's language.
- A statement's accounts flow through its pages in statement order. A long paragraph pushes the ones after it to a later slot or page; a statement that needs more pages gets continuation pages.
- `preview_report` renders a trial deck and measures it: how full each slot is, where each account landed, which tables were drawn, every overflow. Use it once the sections are written, and again after you change something for the layout.
- When a slot overflows: shorten what lands there (cut the least useful sentence, not the figures a reader needs), hide a breakdown table that adds little (`table: "hide"`), or leave a trivial account without commentary. When a page is thin and an account has a breakdown worth seeing, `table: "show"`.
- The measurement uses the renderer's own font metrics. Real PowerPoint decides the actual line breaks, so leave a little room rather than filling a slot to the last line.
