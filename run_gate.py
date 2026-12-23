#!/usr/bin/env python3
"""The offline gate of FDD Agent 2.0. Free: no model is called, no key is needed, nothing leaves the machine.

    python run_gate.py                 every test
    python run_gate.py --only safety   the modules whose name holds "safety"
    python run_gate.py --jobs 1        one at a time (default: two of three processors, eight at most)
    python run_gate.py --list          the modules, and stop

The tests run with FDD_AGENTIC_OFFLINE=1 in processes of their own, away from this machine's config.yml and template (the tests point the
product at an empty folder of their own). The gate passes when no test failed or errored and no request went past the offline switch to a
provider. A few tests attempt a provider on purpose, to show that the switch counts and refuses it; those attempts are reported apart.

2026-12-22, the owner: the gate wastes time. It ran a module per process, so it took as long as its longest module, and most of that was one
synthetic databook read again for every test (tests/support.py reads it once now). The processes take one test after another from the same
list, so none waits for another; tests that share what their class sets up stay together. No test was taken out for it: 107 s became about 30.

What the gate cannot show is in fdd_utils/docs/LIMITS.md: a real model, the company's template, and real PowerPoint on Windows."""
from __future__ import annotations

import argparse
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

ROOT = Path(__file__).resolve().parent

#: module -> what it is evidence of (the letters are those of the acceptance sheet). Taken in this order: the longest single pieces first.
MODULES = {
    "tests.test_independent": "A  runs alone from a clean folder; the package holds nothing private",
    "tests.test_ui_and_deck": "D  the page through Streamlit's harness; the deck, its marks and its sidecars",
    "tests.test_agent_behaviour": "B  the agent decides from tool results (B1-B8), one runner under both protocols",
    "tests.test_financial_safety": "C  nothing unsupported ships as fact; a changed workbook; people and permissions",
    "tests.test_scope": "C  what of a workbook is the report's: hidden cells, other companies' tables",
    "tests.test_runtime": "the parts: reply reader, call checks, context, budget, handles, the offline switch",
    # from the first product's gate (2026-12-23): the ones that hold a layer both have
    "tests.test_delivery_decision": "the layers: when a deck is ready, for review, or blocked",
    "tests.test_reconciliation_selection": "the layers: which accounts are written up",
    "tests.test_date_labels": "the layers: a tab's dates, and which row they are read from",
    "tests.test_same_tab_support": "the layers: the other tables on an account's own tab",
    "tests.test_subtable_selection": "the layers: which accounts get a table on a slide",
    "tests.test_label_normalization": "the layers: a sheet's name against an account's",
    "tests.test_console_guard": "the layers: a click in the Windows console does not stop the page",
}


# -- one process of the gate ---------------------------------------------------------------------------------------------------------

def _worker() -> int:
    """Run what is named on stdin, one test (or class) a line, and answer each with a line of JSON. What a test prints goes nowhere."""
    answers = os.fdopen(os.dup(1), "w", encoding="utf-8")
    os.dup2(os.open(os.devnull, os.O_WRONLY), 1)
    os.environ["FDD_AGENTIC_OFFLINE"] = "1"
    sys.path.insert(0, str(ROOT))
    from fdd_utils import offline
    for line in sys.stdin:
        name, started, before = line.strip(), time.time(), offline.totals()
        suite = unittest.defaultTestLoader.loadTestsFromName(name)
        with open(os.devnull, "w", encoding="utf-8") as quiet:
            result = unittest.TextTestRunner(stream=sys.stderr if os.environ.get("FDD_GATE_VERBOSE") else quiet, verbosity=1).run(suite)
        provider = {key: value - before.get(key, 0) for key, value in offline.totals().items()}
        failed = [{"test": test.id(), "what": text.strip().splitlines()[-1][:300], "trace": text[-1800:]} for test, text in result.failures + result.errors]
        answers.write(json.dumps({"ran": result.testsRun, "failures": len(result.failures), "errors": len(result.errors), "failed": failed,
                                  "skipped": [{"test": test.id(), "why": why} for test, why in result.skipped], "provider": provider,
                                  "seconds": round(time.time() - started, 2)}) + "\n")
        answers.flush()
    return 0


def _start(shared: str) -> "subprocess.Popen[str]":
    env = dict(os.environ, FDD_AGENTIC_OFFLINE="1", PYTHONIOENCODING="utf-8", FDD_GATE_SHARED=shared)
    for name in ("PYTHONPATH", "FDD_AGENTIC_HOME", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_DATA", "FDD_AGENTIC_SYNC", "FDD_RESPONSE_CACHE"):
        env.pop(name, None)
    said = None if os.environ.get("FDD_GATE_VERBOSE") else open(os.path.join(shared, "said.txt"), "a", encoding="utf-8")
    try:
        return subprocess.Popen([sys.executable, str(ROOT / "run_gate.py"), "--worker"], cwd=str(ROOT), env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                stderr=said, text=True, encoding="utf-8", errors="replace")
    finally:
        if said is not None:
            said.close()


def _serve(worker: "subprocess.Popen[str]", shared: str, units: "queue.Queue[Tuple[str, str]]", done: Callable[[str, str, Dict[str, Any]], None]) -> None:
    """Give one process its next test until there is none left. A process that died is that test's error, and another takes its place."""
    while True:
        try:
            module, name = units.get_nowait()
        except queue.Empty:
            break
        try:
            worker.stdin.write(name + "\n")
            worker.stdin.flush()
            line = worker.stdout.readline()
        except OSError:
            line = ""
        if line:
            done(module, name, json.loads(line))
            continue
        code = worker.wait()
        done(module, name, {"ran": 0, "failures": 0, "errors": 1, "skipped": [], "provider": {"attempted": 0, "sent": 0}, "seconds": 0,
                            "failed": [{"test": name, "what": f"the process running it ended (exit {code})", "trace": _last_words(shared)}]})
        worker = _start(shared)
    worker.stdin.close()
    worker.wait()


def _last_words(shared: str) -> str:
    path = Path(shared) / "said.txt"
    return path.read_text(encoding="utf-8", errors="replace")[-1800:] if path.exists() else ""


def _units(module: str) -> List[str]:
    """What of a module can run apart: each test, or a whole class when its tests share what setUpClass made."""
    names: List[str] = []
    pending = [unittest.defaultTestLoader.loadTestsFromName(module)]
    while pending:
        for item in pending.pop():
            if isinstance(item, unittest.TestSuite):
                pending.append(item)
                continue
            kind = type(item)
            together = getattr(kind.setUpClass, "__func__", None) is not unittest.TestCase.setUpClass.__func__
            name = f"{kind.__module__}.{kind.__qualname__}" if together else item.id()
            if name not in names:
                names.append(name)
    return names


# -- the gate --------------------------------------------------------------------------------------------------------------------------

def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="The offline gate of FDD Agent 2.0 (free: no model call).")
    parser.add_argument("--only", help="run the modules whose name holds this")
    parser.add_argument("--jobs", type=int, default=max(2, min(8, (os.cpu_count() or 4) * 2 // 3)))
    parser.add_argument("--list", action="store_true")
    parser.add_argument("--json", help="also write the full result to this file")
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    if args.worker:
        return _worker()
    modules = [m for m in MODULES if not args.only or args.only in m]
    if args.list or not modules:
        for name in modules or MODULES:
            print(f"{name:<34} {MODULES[name]}")
        return 0 if modules else 1
    sys.path.insert(0, str(ROOT))
    from fdd_utils import version
    print(f"FDD Agent {version.__version__} offline gate   code {version.code_fingerprint()}   python {sys.version.split()[0]} on {sys.platform}", flush=True)
    started = time.time()
    shared = tempfile.mkdtemp(prefix="fdd-gate-")
    try:
        results = _run_all(modules, max(1, args.jobs), shared)
    finally:
        shutil.rmtree(shared, ignore_errors=True)
    ran = failures = errors = sent = attempted = 0
    skipped: List[Dict[str, str]] = []
    for module in modules:
        r = results[module]
        bad = r["failures"] + r["errors"]
        ran, failures, errors = ran + r["ran"], failures + r["failures"], errors + r["errors"]
        sent, attempted = sent + r["provider"]["sent"], attempted + r["provider"]["attempted"]
        skipped += r["skipped"]
        print(f"  {module:<34} {r['ran'] - bad - len(r['skipped']):>3} passed {bad:>3} failed {len(r['skipped']):>3} skipped {r['seconds']:>6.0f}s of work")
    for module in modules:
        for item in results[module].get("failed") or []:
            print(f"\nFAILED {item['test']}\n  {item['what']}\n{item['trace']}")
    for item in skipped:
        print(f"  skipped {item['test']}: {item['why']}")
    passed = not failures and not errors and sent == 0 and ran > 0
    print(f"total  {ran - failures - errors - len(skipped)} passed, {failures} failed, {errors} errors, {len(skipped)} skipped, of {ran} tests in {time.time() - started:.0f}s")
    print(f"provider requests sent: {sent}   (attempts refused by the offline switch: {attempted - sent}"
          + (", made on purpose by the tests of the switch)" if attempted - sent else ")"))
    print("GATE PASSED" if passed else "GATE FAILED")
    if args.json:
        Path(args.json).write_text(json.dumps({"passed": passed, "code": version.code_fingerprint(), "modules": results}, indent=1), encoding="utf-8")
    return 0 if passed else 1


def _run_all(modules: List[str], jobs: int, shared: str) -> Dict[str, Dict[str, Any]]:
    """Every test of `modules` over `jobs` processes; module -> its results added up."""
    workers = [_start(shared) for _ in range(jobs)]                          # they load the product while the list is made here
    results = {m: {"module": m, "ran": 0, "failures": 0, "errors": 0, "skipped": [], "failed": [], "provider": {"attempted": 0, "sent": 0},
                   "seconds": 0.0, "took": {}} for m in modules}
    units: "queue.Queue[Tuple[str, str]]" = queue.Queue()
    for module in modules:
        for name in _units(module):
            units.put((module, name))
    total, lock = units.qsize(), threading.Lock()
    try:
        from tqdm import tqdm
        bar: Any = tqdm(total=total, desc="gate", unit="test", dynamic_ncols=True, file=sys.stderr)
    except Exception:                                                        # noqa: BLE001
        bar = None

    def done(module: str, name: str, out: Dict[str, Any]) -> None:
        with lock:
            r = results[module]
            for key in ("ran", "failures", "errors", "skipped", "failed", "seconds"):
                r[key] = r[key] + out[key]
            for key in ("attempted", "sent"):
                r["provider"][key] += out["provider"].get(key, 0)
            r["took"][name] = out["seconds"]
            if bar is not None:
                bar.update(1)

    threads = [threading.Thread(target=_serve, args=(worker, shared, units, done)) for worker in workers]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    if bar is not None:
        bar.close()
    return results


if __name__ == "__main__":
    sys.exit(main())
