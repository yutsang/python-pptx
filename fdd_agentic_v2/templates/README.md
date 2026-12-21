# The deck template

Put the company's template here as `template.pptx`. It is private: it is not in the package and it is never committed.

Without it the product still runs. Decks are then drawn on a plain stand-in the product builds itself, and every delivery says so
(`STAND_IN_TEMPLATE`, for review), because the layout is not the company's.

What the renderer needs from the template's first slide: the shapes `projTitle`, `coSummaryShape`, `Text-commentary`, `textMainBullets`
and `Table Placeholder`. `python fdd_agent.py check` says whether a template was found; the agent reads its slots with the tool
`read_template`.

Another template for one run: `python fdd_agent.py run ... --template path/to/other.pptx`.
