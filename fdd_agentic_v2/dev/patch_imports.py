"""The import patches applied to the copied modules, once (development tool): the verifier's helpers now live in ai/figures.py, a tool's refusal in
errors.py, and the survey in sources/survey.py. Exact text replacements that must match; a second run changes nothing."""
from pathlib import Path

V2 = Path(__file__).resolve().parents[1]
PATCHES = [
    ("fdd_agentic/sources/investigate.py", "from ..ai import claims as cl\nfrom . import harness as H\n", "from ..ai import figures as cl\n"),
    ("fdd_agentic/sources/investigate.py", "    from .tools import ToolError\n    return ToolError(code, message, data)\n",
     "    from ..errors import ToolError\n    return ToolError(code, message, data)\n"),
    ("fdd_agentic/sources/investigate.py", "    from .tools import _account as resolve\n    return resolve(session, name)\n",
     "    from ..errors import resolve_account as resolve\n    return resolve(session, name)\n"),
    ("fdd_agentic/sources/investigate.py", '    own = own_sheets(contract) if (contract is not None and H.on(session, "focus")) else None\n',
     "    own = own_sheets(contract) if contract is not None else None       # always, here: in the first product this ranking sat behind agent.harness\n"),
    ("fdd_agentic/sources/explore.py", "    from .tools import ToolError\n    return ToolError(code, message, data)\n",
     "    from ..errors import ToolError\n    return ToolError(code, message, data)\n"),
    ("fdd_agentic/sources/state.py", "    from . import graph as G\n", "    from . import survey as G\n"),
    ("fdd_agentic/sources/session.py", "    from ..ai import claims as cl\n", "    from ..ai import figures as cl\n"),
    ("fdd_agentic/ai/bridge_contract.py", "    from . import claims as CL\n", "    from . import figures as CL\n"),
    ("fdd_agentic/pptx/bridge_slides.py", "    from fdd_agentic.ai.claims import _wan\n", "    from fdd_agentic.ai.figures import _wan\n"),
]
changed = 0
for name, old, new in PATCHES:
    path = V2 / name
    text = path.read_text(encoding="utf-8")
    if old not in text:
        if new in text:
            continue
        raise SystemExit(f"{name}: the text to replace was not found:\n{old}")
    path.write_text(text.replace(old, new), encoding="utf-8")
    changed += 1
print(f"{changed} of {len(PATCHES)} patches applied")
