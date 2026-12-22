"""A whole run of the agent runtime, printed turn by turn (free: no model is called).

    python -m tests.show_trace                 print the trace
    python -m tests.show_trace --markdown      the same, as docs/TRACE.md is written

The model's place is taken by the scripted analysts of tests/analysts.py, chained into one report over the synthetic databook. They are not a
model: each chooses its next call from what the tools answered, by rules written for these tests. Everything else is the product as it runs for
a real model: product.run_report, the provider adapter, the registry and its permissions, the evidence ledger, the checks on every paragraph,
the session, the trial deck and the delivery decision. So the trace shows what the runtime does with an agent's decisions, and says nothing
about how well any real model decides. A real model's trace is read the same way:  python fdd_agent.py trace <session> --full
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, Iterator, List

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def _brief(result: Dict[str, Any]) -> str:
    """A tool's answer in one line: the refusal, or the short fields and the size of the long ones."""
    if not result.get("ok", True):
        error = result.get("error") or {}
        return f"REFUSED {error.get('code')}: {str(error.get('message') or '')[:150]}"
    parts: List[str] = []
    for key, value in result.items():
        if key == "ok":
            continue
        if isinstance(value, bool) or isinstance(value, (int, float)):
            parts.append(f"{key}={value}")
        elif isinstance(value, str) and len(value) <= 48:
            parts.append(f"{key}={value!r}")
        elif isinstance(value, list):
            parts.append(f"{key}: {len(value)}")
        elif isinstance(value, dict) and key in ("tie", "delivery", "counts"):
            inner = ", ".join(f"{k}={v!r}" for k, v in value.items() if isinstance(v, (str, int, float, bool)) and len(str(v)) <= 40)
            parts.append(f"{key}({inner})")
    return "ok  " + "; ".join(parts)[:210]


def _args(args: Dict[str, Any]) -> str:
    shown = []
    for key, value in args.items():
        if key == "paragraphs":
            shown.append(f"paragraphs: {len(value)}")
        elif isinstance(value, (list, dict)):
            shown.append(f"{key}={json.dumps(value, ensure_ascii=False)[:60]}")
        else:
            shown.append(f"{key}={value!r}"[:70])
    return ", ".join(shown)


def policy() -> Any:
    """The model's stand-in for this run: four scripted analysts, one after the other, and then the demo analyst for everything they left."""
    from fdd_agentic.runtime.scripted import DemoAnalyst
    from tests import analysts as A
    from tests.support import Script

    def play(view: List[Dict[str, Any]]) -> Iterator[Dict[str, Any]]:
        yield from A.unmatched_tabs(view)                 # tabs no rule describes: a mapping proposed and kept, a schedule in yuan pinned
        yield from A.receivables("AR")(view)              # the answer is in a table beside the schedule
        yield from A.cross_account(first="AP")(view)      # a note under one account sends it back to another, already written
        yield from A.unexplained("Cost")(view)            # nothing explains the movement: an open item, and a look-alike amount left alone

    return A.BeforeSubmit(Script(play, then=DemoAnalyst()), A.bridge_reasons)


def run() -> Dict[str, Any]:
    tmp = Path(tempfile.mkdtemp(prefix="fdd-agentic-trace-"))
    kept = {k: os.environ.get(k) for k in ("FDD_AGENTIC_DATA", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_OFFLINE")}
    os.environ.update(FDD_AGENTIC_DATA=str(tmp / "data"), FDD_AGENTIC_CONFIG=str(tmp / "no-config.yml"),
                      FDD_AGENTIC_TEMPLATE=str(tmp / "no-template.pptx"), FDD_AGENTIC_OFFLINE="1")
    try:
        from fdd_agentic import offline, product
        from fdd_agentic.demo.databook import build_demo_databook
        from fdd_agentic.runtime.provider import Provider, ScriptedBackend

        session = product.start_report(build_demo_databook(str(tmp / "databook.xlsx")), include_bridges=True)
        provider = Provider(ScriptedBackend(policy(), name="scripted-analysts", native_tools=True), protocol="native")
        outcome = product.run_report(session, provider=provider)
        exported = product.export_report(session, str(tmp / "trace.pptx"))
        turns: List[Dict[str, Any]] = []
        for entry in session.conversation:
            if entry.get("role") == "assistant":
                turns.append({"say": str(entry.get("text") or ""), "calls": []})
            elif entry.get("role") == "tool" and turns:
                turns[-1]["calls"].append({"n": entry.get("n"), "tool": entry.get("name"), "args": entry.get("args") or {}, "result": entry.get("result") or {}})
        findings: Dict[str, int] = {}
        for item in exported["delivery"]["findings"]:
            name = f"{item['severity']}:{item['code']}"
            findings[name] = findings.get(name, 0) + 1
        return {"outcome": outcome, "run": dict(session.runs[-1]), "turns": turns, "delivery": exported["status"], "findings": findings,
                "sections": {key: (len(section.paragraphs), len(section.open_items)) for key, section in session.report.sections.items()},
                "slides": len(exported["layout"]["pages"]), "provider": offline.totals(), "trace": len(session.trace), "budget": dict(session.budget)}
    finally:
        for key, value in kept.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        shutil.rmtree(tmp, ignore_errors=True)


def lines(seen: Dict[str, Any], markdown: bool = False) -> List[str]:
    from fdd_agentic import version
    run_ = seen["run"]
    out: List[str] = []
    if markdown:
        out += ["# A run of the agent runtime, turn by turn", "",
                "Written by `python -m tests.show_trace --markdown`. Free: no model was called.", "",
                "The model's place is taken by the scripted analysts of `tests/analysts.py`, chained into one report over the synthetic databook "
                "(`fdd_agentic/demo/databook.py`: made-up figures, no client). They are not a model. Each chooses its next call from what the tools "
                "answered, by rules written for the tests. Everything else is the product as a real model meets it: `product.run_report`, the provider "
                "adapter, the tool registry and its permissions, the evidence ledger, the check on every paragraph, the session, the trial deck and "
                "the delivery decision. The trace therefore shows what the runtime does with an agent's decisions. It says nothing about how well a "
                "real model decides: that takes a finished run on one, and there is none yet.", "",
                "A real run is read the same way: `python fdd_agent.py trace <session> --full`.", "", "```text"]
    out.append(f"FDD Agent {version.__version__}   model: {run_.get('model')}   tool calls: {run_.get('protocol')}")
    out.append(f"run ended {seen['outcome']['status']}: {seen['outcome']['why']}   {run_.get('turns')} turns, {seen['trace']} tool calls, "
               f"{run_.get('format_errors')} unreadable replies")
    out.append("")
    for number, turn in enumerate(seen["turns"], 1):
        out.append(f"turn {number:<3} {turn['say']}")
        for call in turn["calls"]:
            out.append(f"   #{call['n']:<3} {call['tool']}({_args(call['args'])})")
            out.append(f"        -> {_brief(call['result'])}")
            for problem in (call["result"].get("problems") or []) if call["tool"] == "preview_report" else []:
                out.append(f"           {problem.get('code')}: {str(problem.get('message') or '')[:330]}")
    out.append("")
    out.append("sections (paragraphs, open items): " + ", ".join(f"{key} {value[0]}/{value[1]}" for key, value in seen["sections"].items()))
    out.append(f"deck: {seen['slides']} slides   delivery decided by Python: {seen['delivery']}")
    for name in sorted(seen["findings"]):
        out.append(f"   {seen['findings'][name]} x {name}")
    spent = seen.get("budget") or {}
    out.append(f"requests the loop made of its model: {spent.get('calls', 0)}; their size added up: about "
               f"{int(spent.get('prompt_tokens') or 0) + int(spent.get('completion_tokens') or 0):,} tokens (an estimate from the text: every request sends the "
               "conversation so far)")
    out.append(f"provider requests: {seen['provider']['attempted']} attempted, {seen['provider']['sent']} sent")
    if markdown:
        out.append("```")
    return out


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(description="A whole run of the agent runtime with scripted analysts, printed turn by turn (no model call).")
    parser.add_argument("--markdown", action="store_true", help="as docs/TRACE.md is written")
    args = parser.parse_args(argv)
    try:
        sys.stdout.reconfigure(encoding="utf-8")                              # type: ignore[union-attr]
    except Exception:                                                        # noqa: BLE001
        pass
    print("\n".join(lines(run(), markdown=args.markdown)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
