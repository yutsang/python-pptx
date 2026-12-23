"""FDD Agent: one model, one tool-call loop, one report session. Python holds every figure; the agent decides what to look at and what to say.

    runtime/   the loop, the provider adapters, the tool registry, the budget and the context
    tools/     what the agent can do: read the workbook, get evidence, compute, edit the report, try the layout, submit
    report/    the report session and its state, the evidence handles, the hard checks, the deck
    sources/   the workbook as Python read it (no model)
    workbook/  ai/  pptx/  the deterministic layers, copied from the first product
    ui/        the Streamlit page

"The first product", in a comment anywhere here, is the one that stood in this folder until 2026-12-23. Its code, and the record of what was copied from it
and what was changed (fdd_agentic_v2/docs/PROVENANCE.json), are at 1586f25.
"""
from . import own_packages
from .version import __version__, code_fingerprint  # noqa: F401

own_packages.use()                                                           # before anything here imports lxml
