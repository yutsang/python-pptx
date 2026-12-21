"""FDD Agent 2.0: one model, one tool-call loop, one report session. Python holds every figure; the agent decides what to look at and what to say.

    runtime/   the loop, the provider adapters, the tool registry, the budget and the context
    tools/     what the agent can do: read the workbook, get evidence, compute, edit the report, try the layout, submit
    report/    the report session and its state, the evidence handles, the hard checks, the deck
    sources/   the workbook as Python read it (no model)
    workbook/  ai/  pptx/  the deterministic layers copied from the first product (docs/PROVENANCE.json)
    ui/        the Streamlit page
"""
from .version import __version__, code_fingerprint  # noqa: F401
