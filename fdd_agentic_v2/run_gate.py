#!/usr/bin/env python3
"""The offline gate of FDD Agent 2.0. Free: no model is called, no key is needed, nothing leaves the machine.

    python run_gate.py                 every test module, each in its own process
    python run_gate.py --only safety   the modules whose name holds "safety"
    python run_gate.py --jobs 1        one at a time (default 3)
    python run_gate.py --list          the modules, and stop

Each module runs with FDD_AGENTIC_OFFLINE=1 in a process of its own, away from this machine's config.yml and template (the tests point the
product at an empty folder of their own). The gate passes when no test failed or errored and no request went past the offline switch to a
provider. A few tests attempt a provider on purpose, to show that the switch counts and refuses it; those attempts are reported apart.

What the gate cannot show is in docs/LIMITS.md: a real model, the company's template, and real PowerPoint on Windows."""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
import unittest
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Dict, List

ROOT = Path(__file__).resolve().parent

#: module -> what it is evidence of (the letters are those of the acceptance sheet)
MODULES = {
    "tests.test_runtime": "the parts: reply reader, call checks, context, budget, handles, the offline switch",
    "tests.test_agent_behaviour": "B  the agent decides from tool results (B1-B8), one runner under both protocols",
    "tests.test_financial_safety": "C  nothing unsupported ships as fact; a changed workbook; people and permissions",
    "tests.test_ui_and_deck": "D  the page through Streamlit's harness; the deck, its marks and its sidecars",
    "tests.test_independent": "A  runs alone from a clean folder; the package holds nothing private",
}


def _child(module: str) -> int:
    """Run one module here and print its result as one JSON line (the last line of stdout)."""
    os.environ["FDD_AGENTIC_OFFLINE"] = "1"
    sys.path.insert(0, str(ROOT))
    started = time.time()
    suite = unittest.defaultTestLoader.loadTestsFromName(module)
    with open(os.devnull, "w", encoding="utf-8") as quiet:
        result = unittest.TextTestRunner(stream=sys.stderr if os.environ.get("FDD_GATE_VERBOSE") else quiet, verbosity=1).run(suite)
    from fdd_agentic import offline
    failed = [{"test": test.id(), "what": text.strip().splitlines()[-1][:300], "trace": text[-1800:]} for test, text in result.failures + result.errors]
    print(json.dumps({"module": module, "ran": result.testsRun, "failures": len(result.failures), "errors": len(result.errors),
                      "skipped": [{"test": test.id(), "why": why} for test, why in result.skipped], "failed": failed,
                      "provider": offline.totals(), "old_package_loaded": "fdd_utils" in sys.modules, "seconds": round(time.time() - started, 1)}))
    return 0 if result.wasSuccessful() else 1


def _run(module: str, python: str) -> Dict[str, Any]:
    env = dict(os.environ, FDD_AGENTIC_OFFLINE="1", PYTHONIOENCODING="utf-8")
    for name in ("PYTHONPATH", "FDD_AGENTIC_HOME", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_DATA", "FDD_AGENTIC_SYNC", "FDD_RESPONSE_CACHE"):
        env.pop(name, None)
    started = time.time()
    done = subprocess.run([python, str(ROOT / "run_gate.py"), "--module", module], cwd=str(ROOT), env=env, capture_output=True, text=True, encoding="utf-8",
                          errors="replace")
    last = next((line for line in reversed(done.stdout.strip().splitlines()) if line.startswith("{")), "")
    try:
        out = json.loads(last)
    except Exception:                                                        # noqa: BLE001 -- the module did not get as far as a result
        out = {"module": module, "ran": 0, "failures": 0, "errors": 1, "skipped": [], "provider": {"attempted": 0, "sent": 0}, "old_package_loaded": False,
               "failed": [{"test": module, "what": "the module did not run to its end", "trace": (done.stderr or done.stdout)[-1800:]}]}
    out["seconds"] = round(time.time() - started, 1)
    return out


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(description="The offline gate of FDD Agent 2.0 (free: no model call).")
    parser.add_argument("--only", help="run the modules whose name holds this")
    parser.add_argument("--jobs", type=int, default=3)
    parser.add_argument("--list", action="store_true")
    parser.add_argument("--json", help="also write the full result to this file")
    parser.add_argument("--module", help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    if args.module:
        return _child(args.module)
    modules = [m for m in MODULES if not args.only or args.only in m]
    if args.list or not modules:
        for name in modules or MODULES:
            print(f"{name:<30} {MODULES[name]}")
        return 0 if modules else 1
    sys.path.insert(0, str(ROOT))
    from fdd_agentic import version
    print(f"FDD Agent {version.__version__} offline gate   code {version.code_fingerprint()}   python {sys.version.split()[0]} on {sys.platform}", flush=True)
    started = time.time()
    results: Dict[str, Dict[str, Any]] = {}
    bar = None
    try:
        from tqdm import tqdm
        bar = tqdm(total=len(modules), desc="gate", unit="module", dynamic_ncols=True, file=sys.stderr)
    except Exception:                                                        # noqa: BLE001
        bar = None
    with ThreadPoolExecutor(max_workers=max(1, min(args.jobs, len(modules)))) as pool:
        futures = {pool.submit(_run, module, sys.executable): module for module in modules}
        for future in as_completed(futures):
            module = futures[future]
            results[module] = future.result()
            if bar is not None:
                bar.set_description(module.split(".")[-1][:28])
                bar.update(1)
            else:
                print(f"  done {module}", flush=True)
    if bar is not None:
        bar.close()
    ran = failures = errors = sent = attempted = 0
    skipped: List[Dict[str, str]] = []
    for module in modules:
        r = results[module]
        bad = r["failures"] + r["errors"]
        ran, failures, errors = ran + r["ran"], failures + r["failures"], errors + r["errors"]
        sent, attempted = sent + r["provider"]["sent"], attempted + r["provider"]["attempted"]
        skipped += r["skipped"]
        print(f"  {module:<30} {r['ran'] - bad - len(r['skipped']):>3} passed {bad:>3} failed {len(r['skipped']):>3} skipped {r['seconds']:>6.0f}s"
              + ("   LOADED fdd_utils" if r.get("old_package_loaded") else ""))
    for module in modules:
        for item in results[module].get("failed") or []:
            print(f"\nFAILED {item['test']}\n  {item['what']}\n{item['trace']}")
    for item in skipped:
        print(f"  skipped {item['test']}: {item['why']}")
    old = [m for m in modules if results[m].get("old_package_loaded")]
    passed = not failures and not errors and sent == 0 and not old and ran > 0
    print(f"total  {ran - failures - errors - len(skipped)} passed, {failures} failed, {errors} errors, {len(skipped)} skipped, of {ran} tests in {time.time() - started:.0f}s")
    print(f"provider requests sent: {sent}   (attempts refused by the offline switch: {attempted - sent}"
          + (", made on purpose by the tests of the switch)" if attempted - sent else ")"))
    if old:
        print("the first product's package (fdd_utils) was loaded in: " + ", ".join(old))
    print("GATE PASSED" if passed else "GATE FAILED")
    if args.json:
        Path(args.json).write_text(json.dumps({"passed": passed, "code": version.code_fingerprint(), "modules": results}, indent=1), encoding="utf-8")
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
