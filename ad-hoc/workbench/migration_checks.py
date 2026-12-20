"""One command for every offline acceptance suite of the agent migration.

    python ad-hoc/workbench/migration_checks.py [--json out.json] [--only NAME ...] [--list]

Zero tokens. Every suite is a unittest module under ad-hoc/workbench; this runs
them in one process with the provider blocked (run_identity.offline_provider_block),
so a suite that reaches for a model fails the run instead of quietly spending.

Exit status is 1 when any test fails or errors, when a listed suite is missing or
runs no tests, or when any provider call was attempted. The JSON report carries
the code revision and library versions so a result can be tied to the code that
produced it; it never contains workbook content.

    --selfcheck   runs a deliberately failing suite through the same machinery
                  and exits 0 only if the runner reports it as a failure (a gate
                  that cannot fail is not a gate)

Faster (2026-12-11; the whole run was 15 minutes in one process):
    --jobs N      one process per suite, N at a time, the slowest first. A suite that fails while others run is run once more alone;
                  one that then passes is reported as FLAKY under load (it passed alone) and does not turn the run red.
    --record      each suite that passes leaves a record of what it ran (impact_map.py), so the next run can skip what a change cannot reach
    --affected    run only the suites whose record says something they ran has changed, plus a suite with no record, plus the two that
                  check the manifests and the imports. After a green run of the suites it chose, their records are current.
    --full        with --affected: ignore the records and run everything (and write every record again)

Under four minutes (2026-12-11; a full run was ten):
    a suite that took more than --shard-target seconds last time is cut into up to eight processes (its tests dealt out longest first by the seconds each
    took last time, kept in the suite's record; a class with a setUpClass is not cut), and the baseline check (--baseline LABEL, when something it ran has changed or
    with --full) runs beside the suites as one more process instead of after them. --jobs 0 is as many processes as the machine has cores, eight at most (the efficiency
    cores of a laptop only make the last one late). The suites of a run also share one real read of each databook (gate_cache.py: the first
    process to ask reads it, the rest get a copy, and a copy counts in a suite's record as the read it stands for); --no-load-cache turns that off.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import math
import subprocess
import os
import re
import sys
import time
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))

#: Registration order is run order. Add a suite here when its module lands.
SUITES = [
    "test_reconciliation_selection",
    "test_delivery_decision",
    "test_evidence_contract",
    "test_sheet_visibility",
    "test_tab_context",
    "test_subtable_selection",
    "test_same_tab_support",
    "test_extraction_reuse",
    "test_variants_build",
    "test_label_normalization",
    "test_harness",
    "test_image_support",
    "test_chat_lookup",
    "test_findings_metrics",
    "test_ui_jobs",
    "test_date_labels",
    "test_claims",
    "test_agent_tools",
    "test_agent_controller",
    "test_deck_lineage",
    "test_deck_review",         # a client deck review: an account kept by its tab, the statement's order, coloured explanations, IS headers, page titles; template parts skip without it
    "test_agent_flows",
    "test_workspace",
    "test_routing",
    "test_baseline_pack",
    "test_text_transfer",
    "test_databook_dump",
    "test_extract_private_settings",
    "test_codemap",
    "test_agent_workflow",
    "test_agent_research",
    "test_issue_cases",
    "test_config_report",
    "test_public_config",
    "test_import_audit",
    "test_baseline_snapshot",
    "test_stale_files",
    "test_slim_compare",
    "test_verify_update",
    "test_deck_peek",
    "test_book",
    "test_app_book",
    "test_review_flow",         # the app's workspace (a tab per account, a chat in each, one OK per step: data, then comments); real-book, skipped without a workbook
    "test_findings",            # step 4: the key findings of the whole book; each figure is worked out again by Python from the model's expression; no model
    "test_buyside",             # agent.buyside: the buyer's-adviser rule and the team's sentences in the writer's prompt; the prompt without the flag is unchanged
    "test_acceptance_findings", # the acceptance run of step 4: which books it picks and the line it reads off each run; a stub run
    "test_state",               # the one state of a databook and the agent's raw moves on the workbook (map, grep, stages, read, bind); no model
    "test_explore",             # bindings: Python's reading, a range the agent binds, the gates, the facts, the survey and findings with the new tools; scripted
    "test_graph",               # the Financials-first survey: a state graph (inventory, locate, support) with a supervisor and gates, no model; real-book part skips without a workbook
    "test_layout",              # which column of a tab is the item and which the category: describe, propose, apply, take back; real-book parts skip without a workbook
    "test_overview_unit",       # page 1 of a deck says thousands and shows thousands with no Financials sheet; skipped without FDD_FLOW_WORKBOOK or databook.xlsx and the template
    "test_app_flows",           # the real app on a real workbook with a scripted writer; skipped without FDD_FLOW_WORKBOOK or databook.xlsx and the template
    "test_score_review",
    "test_agent_panel",
    "test_impact_map",           # which suites a change can reach: what each suite ran, hashed; --affected runs only those
    "test_static_names",         # a name used and not defined (pyflakes), found without running the line; needs pyflakes
    "test_privacy_check",        # what a public repo must never hold (client material, config, keys), in tracked files and history; privacy_check.py
    "test_prove_red",            # a test a commit adds or changes must fail on the code before it; prove_red.py unpacks the base and runs the touched methods there
    "test_verifier_corpus",      # the verifier's two-sided table: sentences it must refuse and sentences it must keep, one row each; a row per review counterexample
    "test_codebase_index",       # CODEBASE.md names only paths and names that exist (the index is hand-written and carries no line numbers)
    "test_summary_budget",       # agent.overview_fit: the summary is written to the size the template's band holds; the measurement taken out of the generator gives its old numbers
    "test_console_guard",        # a classic Windows console pauses every write of the app while a selection is open: QuickEdit is switched off at start-up (fake kernel32; the real console needs the company machine)
    "test_nav_qoe_toggle",       # the "inc NAV&QoE" tick box in the left panel: there, unticked, kept across reruns, read in one place, run_for_state, which hands it to the book
    "test_bridges",              # agent.nav_qoe phase 1: the QoE and NAV bridge tables found from their labels, read with formulas and hidden rows, held to their CHECK row
    "test_nav_qoe_pages",        # agent.nav_qoe first slice: the QoE and NAV pages drawn from the bridge tables, appended to the deck, findings, both switches; with the real template a scripted export
    "test_bridge_contract",      # agent.nav_qoe phase 2: the QoE and NAV tables as evidence contracts (period headers, unit, roles, hidden rows, blocked cases, remarks as notes) and what the real verifier makes of sentences about them
    "test_nav_qoe_write",        # agent.nav_qoe phases 2b-4: a scripted writer through run_book; only verified sentences reach the pages, refusals are listed, a person's remark is a citable note, the bridge accounts are no statement account, both switches off = the deck as before
    "test_nav_qoe_auto",         # agent.nav_qoe_research: a page with an item that has no reason is asked for the reasons alone, the agent looks in the workbook first and the reason it finds reaches the deck
    "test_nav_qoe_research",     # the search for the reasons holds up: a draft that looked nowhere, evidence kept across a second write and a reopened session, the sidecar, the leads of an amount and the cells traced for an item
    "test_adaptive_research",    # agent.adaptive_research: through run_book, a scripted writer that reads what its last lookup came to before choosing the next; an account and the QoE page, budget, refusals, data that reads as an order, reopened session
    "test_swap_survival",        # the third review's measurement: of the sentences the unit tests verify, how many still pass with two amounts exchanged; printed, and no worse than 7490578
    "test_nav_qoe_step",         # the review's NAV & QoE step (AppTest): the tables, the tick, the button that starts the agent in the background
    "test_pages_compare",        # the QoE and NAV pages held against the team's own report (fdd_agent.py pages --original): figures compared after unit conversion, the report's pages found by title, coverage, the command
    "test_workspace_flows",      # real workbook + archived run named by FDD_FLOW_WORKBOOK / FDD_FLOW_BASE_RUN; skipped without them
]


def _revision() -> str:
    try:
        out = subprocess.run(["git", "-C", str(ROOT), "rev-parse", "--short", "HEAD"],
                             capture_output=True, encoding="utf-8", errors="replace", timeout=5)
        dirty = subprocess.run(["git", "-C", str(ROOT), "status", "--porcelain"],
                               capture_output=True, encoding="utf-8", errors="replace", timeout=5).stdout.strip()
        return out.stdout.strip() + ("+dirty" if dirty else "")
    except Exception:
        return "unknown"


def _load(name: str):
    path = HERE / f"{name}.py"
    if not path.exists():
        return None
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def _indivisible(cls) -> bool:
    """A class with a fixture of its own (setUpClass or tearDownClass) is run whole by one process: its tests may share what the fixture made."""
    return (getattr(cls.setUpClass, "__func__", None) is not unittest.TestCase.setUpClass.__func__
            or getattr(cls.tearDownClass, "__func__", None) is not unittest.TestCase.tearDownClass.__func__)


def _unit_key(test) -> str:
    cls = type(test)
    return f"{cls.__module__}.{cls.__qualname__}" if _indivisible(cls) else test.id()


class _TimedResult(unittest.TextTestResult):
    """The seconds each unit of work took, which is what the next run deals the work out by: a test of a class with no fixture of its own is a unit
    (its own seconds, setUp included), a class with one is a unit as a whole (what ran since the last test ended, so its setUpClass counts)."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.unit_seconds: dict = {}
        self._mark = time.perf_counter()
        self._began = self._mark

    def startTest(self, test):                                       # noqa: N802
        super().startTest(test)
        self._began = time.perf_counter()

    def stopTest(self, test):                                        # noqa: N802
        super().stopTest(test)
        now = time.perf_counter()
        key = _unit_key(test)
        self.unit_seconds[key] = self.unit_seconds.get(key, 0.0) + (now - (self._mark if key != test.id() else self._began))
        self._mark = now


def _iter_tests(suite):
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from _iter_tests(item)
        else:
            yield item


def shard_units(suite) -> list:
    """[(key, what to run, how many tests)] in the order the module has them: one per test, or one per class when the class has a fixture."""
    units = []
    for sub in suite:
        tests = list(_iter_tests(sub)) if isinstance(sub, unittest.TestSuite) else [sub]
        if not tests:
            continue
        if _indivisible(type(tests[0])):
            units.append((_unit_key(tests[0]), sub, len(tests)))
        else:
            units += [(t.id(), t, 1) for t in tests]
    return units


def assign_shards(units: list, count: int, weights: dict, per_test: float) -> dict:
    """{shard: [indexes of units]}: the heaviest class first onto the shard with the least so far. Every shard reads the same weights, so every
    shard gets the same answer and each class is run by exactly one of them. A class the record does not know weighs its tests times the suite's
    average seconds per test."""
    def weight(i):
        key, _, tests = units[i]
        return float(weights[key]) if key in weights else tests * per_test
    load = [0.0] * count
    out = {k: [] for k in range(count)}
    for i in sorted(range(len(units)), key=lambda i: (-weight(i), units[i][0], i)):
        k = min(range(count), key=lambda j: (load[j], j))
        out[k].append(i)
        load[k] += weight(i)
    return out


def run_suite(name: str, module=None, shard=None, plan=None) -> dict:
    """`shard` is (index, count): of the module's test classes, only the ones assign_shards deals to that index (`plan` carries the weights)."""
    module = module or _load(name)
    if module is None:
        return {"suite": name, "status": "MISSING", "tests": 0, "failures": [], "errors": [], "seconds": 0.0}
    suite = unittest.defaultTestLoader.loadTestsFromModule(module)
    if shard is not None and shard[1] > 1:
        units = shard_units(suite)
        mine = assign_shards(units, shard[1], (plan or {}).get("weights") or {}, float((plan or {}).get("per_test") or 1.0))[shard[0]]
        suite = unittest.TestSuite([units[i][1] for i in sorted(mine)])
    # utf-8 on purpose: the default is the Windows code page (cp1252), which cannot hold the Chinese in a failure message and would crash the runner
    stream = open(os.devnull, "w", encoding="utf-8", errors="replace")
    started = time.perf_counter()
    result = unittest.TextTestRunner(stream=stream, verbosity=0, resultclass=_TimedResult).run(suite)
    stream.close()
    failed = [t.id() for t, _ in result.failures] + [t.id() for t, _ in result.errors]
    sharded = shard is not None and shard[1] > 1
    return {
        "suite": name,
        "status": "PASS" if result.wasSuccessful() and (result.testsRun or sharded) else ("NO_TESTS" if not result.testsRun else "FAIL"),
        "tests": result.testsRun,
        "skipped": len(result.skipped),
        "failures": [{"test": t.id(), "message": m.strip().splitlines()[-1][:300], "trace": _trace_tail(m)} for t, m in result.failures],
        "errors": [{"test": t.id(), "message": m.strip().splitlines()[-1][:300], "trace": _trace_tail(m)} for t, m in result.errors],
        "failed_ids": failed,
        "seconds": round(time.perf_counter() - started, 2),
        "unit_seconds": {k: round(v, 2) for k, v in result.unit_seconds.items()},
        # a measurement the gate prints (test_swap_survival: the review's exchange rates, 2026-12-20); a suite's output otherwise goes to its log
        "notes": [str(n)[:400] for n in getattr(module, "GATE_NOTES", None) or []],
    }


def versions() -> dict:
    out = {"python": sys.version.split()[0]}
    for name in ("pandas", "openpyxl", "pptx", "yaml"):
        try:
            module = __import__(name)
            out[name] = getattr(module, "__version__", "?")
        except Exception:
            out[name] = None
    return out


#: Run for every change: they check the manifests and the imports, which any change can break; two seconds together.
ALWAYS = ("test_stale_files", "test_import_audit")


def _impact():
    if str(HERE) not in sys.path:
        sys.path.insert(0, str(HERE))
    import impact_map
    return impact_map


#: A suite that took longer than this last time is cut into at most MAX_SHARDS processes (by test, or by class where the class has a fixture).
SHARD_TARGET_SECONDS = 30.0
MAX_SHARDS = 8


def _run_child(name: str, record: bool, json_path: str, shard=None, plan_path: str = "") -> int:
    """One suite (or one shard of it) in this process, for the parent of --jobs: its report and what it ran go to json_path. The parent writes the
    record, once every shard of the suite has passed."""
    plan = json.loads(Path(plan_path).read_text(encoding="utf-8")) if plan_path else {}
    recorder = _impact().Recorder().start() if record else None     # first, so what fdd_utils runs at import is part of the record
    import gate_cache
    gate_cache.from_environment()                                    # only when the parent of --jobs asked for it (see gate_cache.py)
    from fdd_utils import run_identity
    with run_identity.offline_provider_block() as attempts:
        report = run_suite(name, shard=shard, plan=plan)
    snapshot = recorder.stop() if recorder else None
    Path(json_path).write_text(json.dumps({"report": report, "attempts": list(attempts), "snapshot": snapshot}), encoding="utf-8")
    return 0


def _child_env(workdir: Path, name: str = "", cache_name: str = "load_cache") -> dict:
    """The environment of a suite's process: the run's cache of loaded books (gate_cache.py), unless the suite is one that patches or counts the
    extraction. A retry gets a cache of its own, empty, so a bug that only a cold read shows is not hidden by the copies the first try left."""
    cache = workdir / cache_name
    if name in _uncached_suites() or not (workdir / "load_cache").is_dir():
        return {k: v for k, v in os.environ.items() if k != "FDD_GATE_LOAD_CACHE"}
    if cache_name != "load_cache":
        cache.mkdir(exist_ok=True)
    return dict(os.environ, FDD_GATE_LOAD_CACHE=str(cache))


def _uncached_suites() -> tuple:
    if str(HERE) not in sys.path:
        sys.path.insert(0, str(HERE))
    import gate_cache
    return gate_cache.UNCACHED_SUITES


def _start_child(name: str, record: bool, workdir: Path, index: int = 0, count: int = 1, plan_path: str = "", cache_name: str = "load_cache"):
    out = workdir / f"{name}.{index}.json"
    log = open(workdir / f"{name}.{index}.log", "w", encoding="utf-8", errors="replace")
    cmd = [sys.executable, str(HERE / "migration_checks.py"), "--child", name, "--json", str(out)] + (["--record"] if record else [])
    if count > 1:
        cmd += ["--shard", f"{index}/{count}", "--plan", plan_path]
    return subprocess.Popen(cmd, stdout=log, stderr=subprocess.STDOUT, cwd=str(ROOT), env=_child_env(workdir, name, cache_name)), out, log


def _trace_tail(text: str, lines: int = 4) -> str:
    """The last lines of a traceback, as one line: which statement raised, not only what it raised (a FLAKY first failure used to be `IndexError: list
    index out of range` and nothing else, 2026-12-13)."""
    return " | ".join(x.strip() for x in text.strip().splitlines()[-lines:])[-500:]


def _first_failure_line(entry: dict) -> str:
    return (f"{entry.get('test', '?')}: {entry.get('trace') or entry.get('message', '?')}")[:600]


def _read_child(out: Path) -> tuple:
    try:
        data = json.loads(out.read_text(encoding="utf-8"))
        return data["report"], data.get("attempts", []), data.get("snapshot")
    except (OSError, ValueError, KeyError):
        return None, [], None


def _has_module_fixture(name: str) -> bool:
    """A module with a setUpModule or tearDownModule is run whole by one process: cut into several, each would run it again, and the ones that
    write a stub run into fdd_utils/logs would take each other's `new` folder (test_agent_flows, test_workspace_flows; a review of 1e0f2ca)."""
    try:
        text = (HERE / f"{name}.py").read_text(encoding="utf-8", errors="replace")
    except OSError:
        return False
    return bool(re.search(r"^(?:def (?:setUpModule|tearDownModule)\(|(?:setUpModule|tearDownModule)\s*=|(?:from|import)\b[^\n]*\b(?:setUpModule|tearDownModule)\b)",
                          text, re.MULTILINE))


def _shards_for(name: str, target: float = SHARD_TARGET_SECONDS) -> tuple:
    """(how many processes the suite is cut into, the plan they read). One when it has no record or was quick."""
    record = _impact().read_record(name)
    if not record or _has_module_fixture(name):
        return 1, {}
    seconds, tests, classes = float(record.get("seconds") or 0), int(record.get("tests") or 0), record.get("unit_seconds") or {}
    count = max(1, min(MAX_SHARDS, math.ceil(seconds / max(target, 1.0))))
    if classes:
        count = min(count, len(classes))                         # no more processes than there are units of work
    return count, {"weights": classes, "per_test": (seconds / tests) if tests else 1.0}


def merge_reports(name: str, parts: list) -> dict:
    """The report of a suite from the reports of its shards."""
    if len(parts) == 1:
        return parts[0]
    tests = sum(p["tests"] for p in parts)
    bad = [p for p in parts if p["status"] not in ("PASS",)]
    status = "MISSING" if any(p["status"] == "MISSING" for p in parts) else ("FAIL" if bad else ("PASS" if tests else "NO_TESTS"))
    units: dict = {}
    for p in parts:
        units.update(p.get("unit_seconds") or {})
    return {"suite": name, "status": status, "tests": tests, "skipped": sum(p.get("skipped", 0) for p in parts),
            "failures": [f for p in parts for f in p["failures"]], "errors": [e for p in parts for e in p["errors"]],
            "failed_ids": [i for p in parts for i in p.get("failed_ids", [])], "seconds": round(sum(p["seconds"] for p in parts), 2),
            "unit_seconds": units, "shards": len(parts), "notes": [n for p in parts for n in p.get("notes") or []]}


def merge_snapshots(snapshots: list) -> dict:
    """What the shards of a suite ran, as one record: the same code gives the same hashes, so the union is what the suite ran."""
    out = {"functions": {}, "files": {}}
    for snap in snapshots:
        for rel, blocks in ((snap or {}).get("functions") or {}).items():
            out["functions"].setdefault(rel, {}).update(blocks)
        out["files"].update((snap or {}).get("files") or {})
    return out


def _start_baseline(label: str, workdir: Path):
    """The baseline check as one more process beside the suites, recorded under baseline-LABEL when it is identical."""
    log = open(workdir / "baseline.log", "w", encoding="utf-8", errors="replace")
    cmd = [sys.executable, str(HERE / "impact_map.py"), "run", f"baseline-{label}", str(HERE / "baseline_snapshot.py"), "check", label]
    return subprocess.Popen(cmd, stdout=log, stderr=subprocess.STDOUT, cwd=str(ROOT), env=dict(os.environ, PYTHONHASHSEED="0")), log


def run_parallel(names: list, jobs: int, record: bool, baseline: str = "", shard_target: float = SHARD_TARGET_SECONDS,
                 load_cache: bool = True) -> tuple:
    """([report, ...] in the order of `names`, [provider call attempts], [names that failed under load and passed alone], the baseline's report or None)."""
    import tempfile
    attempts: list = []
    flaky: list = []
    impact = _impact()
    baseline_report = None

    with tempfile.TemporaryDirectory() as tmp:
        workdir = Path(tmp)
        if load_cache:
            (workdir / "load_cache").mkdir()                          # one real read of each book for the run, then copies (gate_cache.py)
        todo = []                                                      # (estimate in seconds, kind, suite, index, count, plan path)
        counts: dict = {}
        for name in names:
            count, plan = _shards_for(name, shard_target)
            counts[name] = count
            plan_path = str(workdir / f"{name}.plan.json")
            Path(plan_path).write_text(json.dumps(plan), encoding="utf-8")
            record_ = impact.read_record(name)
            each = (float(record_.get("seconds") or 60) if record_ else 60.0) / count
            todo += [(each, "suite", name, k, count, plan_path) for k in range(count)]
        if baseline:
            old = impact.read_record(f"baseline-{baseline}")
            todo.append((float((old or {}).get("seconds") or 150), "baseline", f"baseline-{baseline}", 0, 1, ""))
        queue = sorted(todo, key=lambda item: -item[0])                # the slowest first, so the last one does not start when the others are done
        done: dict = {name: {} for name in names}
        snapshots: dict = {name: {} for name in names}
        tried: dict = {name: [] for name in names}
        running: list = []
        started = time.perf_counter()

        def launch(item):
            _, kind, name, index, count, plan_path = item
            if kind == "baseline":
                proc, log = _start_baseline(baseline, workdir)
                return (item, proc, None, log)
            proc, out, log = _start_child(name, record, workdir, index, count, plan_path)
            return (item, proc, out, log)

        def failed_report(name, index, why):
            return {"suite": name, "status": "FAIL", "tests": 0, "failures": [], "seconds": 0.0, "skipped": 0,
                    "errors": [{"test": name, "message": "the suite's process ended without a report: " + why[:200]}]}

        def collect(item, proc, out, log):
            nonlocal baseline_report
            _, kind, name, index, count, _p = item
            log.close()
            if kind == "baseline":
                lines = (workdir / "baseline.log").read_text(encoding="utf-8", errors="replace").splitlines()
                tail = [ln.strip() for ln in lines if any(w in ln for w in ("IDENTICAL", "DIFFERENCE", "no snapshot", "Traceback", "Error"))][-6:]
                baseline_report = {"label": baseline, "status": "PASS" if proc.returncode == 0 else "FAIL", "tail": tail,
                                   "seconds": round(time.perf_counter() - started, 1), "log": lines[-60:]}
                return
            report, got, snap = _read_child(out)
            if report is None:
                last = (workdir / f"{name}.{index}.log").read_text(encoding="utf-8", errors="replace").strip().splitlines()[-1:] or [""]
                report = failed_report(name, index, last[0])
            elif proc.returncode != 0 and report["status"] == "PASS":
                # the report was written and the process then died (an atexit, a teardown): the suite did not end cleanly
                report = dict(report, status="FAIL", errors=list(report.get("errors") or []) + [
                    {"test": name, "message": f"the process ended with exit code {proc.returncode} after it wrote a passing report"}])
            done[name][index], snapshots[name][index] = report, snap
            tried[name] += got
            attempts.extend(got)

        while queue or running:
            while queue and len(running) < jobs:
                running.append(launch(queue.pop(0)))
            time.sleep(0.2)
            for entry in list(running):
                if entry[1].poll() is None:
                    continue
                running.remove(entry)
                collect(*entry)
        for name in names:                                              # a shard that failed: once more alone, with the machine to itself
            for index in sorted(i for i, r in done[name].items() if r["status"] not in ("PASS", "MISSING")):
                first = done[name][index]
                count, plan_path = counts[name], str(workdir / f"{name}.plan.json")
                proc, out, log = _start_child(name, record, workdir, index, count, plan_path, cache_name=f"retry_cache_{name}_{index}")
                proc.wait()
                log.close()
                again, got, snap = _read_child(out)
                if again is not None and again["status"] == "PASS" and proc.returncode == 0:
                    again["first_failure"] = _first_failure_line((first["failures"] + first["errors"] or [{"message": "?"}])[0])
                    done[name][index], snapshots[name][index] = again, snap
                    attempts.extend(got)
                    tried[name] += got
                    if name not in flaky:
                        flaky.append(name)
        reports = []
        for name in names:
            parts = [done[name][k] for k in sorted(done[name])]
            report = merge_reports(name, parts)
            if len(parts) == 1 and "first_failure" in parts[0]:
                report["first_failure"] = parts[0]["first_failure"]
            elif any("first_failure" in p for p in parts):
                report["first_failure"] = next(p["first_failure"] for p in parts if "first_failure" in p)
            reports.append(report)
            if record and report["status"] == "PASS" and not tried[name] and len(parts) == counts[name]:
                impact.write_record(name, dict(merge_snapshots([snapshots[name][k] for k in sorted(snapshots[name])]),
                                               seconds=report["seconds"], tests=report["tests"], unit_seconds=report["unit_seconds"],
                                               skipped=report.get("skipped", 0)))
    return reports, attempts, flaky, baseline_report


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json", default=None, metavar="PATH", help="write the machine-readable report here")
    ap.add_argument("--only", nargs="*", default=None, help="run just these suites")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--selfcheck", action="store_true")
    ap.add_argument("--jobs", type=int, default=1, help="run this many processes at once (0: as many as the machine has cores, eight at most)")
    ap.add_argument("--record", action="store_true", help="write what each passing suite ran into the impact map (one process per suite)")
    ap.add_argument("--affected", action="store_true", help="run only the suites the impact map says a change can reach")
    ap.add_argument("--full", action="store_true", help="with --affected: run everything")
    ap.add_argument("--baseline", default="", metavar="LABEL",
                    help="also check baseline_snapshot.py against this label, as one more process beside the suites, when something it ran has "
                         "changed (always with --full); the run is not green unless it is identical")
    ap.add_argument("--shard-target", type=float, default=SHARD_TARGET_SECONDS, metavar="SECONDS",
                    help="a suite that took longer than this last time is cut into several processes (at most eight)")
    ap.add_argument("--no-load-cache", action="store_true",
                    help="every test reads its workbook itself (the old way; minutes slower): the suites of a gate run share one real read of each book otherwise")
    ap.add_argument("--child", default=None, help=argparse.SUPPRESS)
    ap.add_argument("--shard", default="", help=argparse.SUPPRESS)
    ap.add_argument("--plan", default="", help=argparse.SUPPRESS)
    ap.add_argument("--fingerprint", nargs="*", default=[], metavar="FILE",
                    help="record the sha256 of these workbooks in the report (the sources a real-data suite ran against)")
    args = ap.parse_args()

    if args.list:
        for name in SUITES:
            print(name, "(present)" if (HERE / f"{name}.py").exists() else "(not yet written)")
        return 0

    if args.child:
        shard = tuple(int(x) for x in args.shard.split("/")) if args.shard else None
        return _run_child(args.child, args.record, args.json, shard, args.plan)

    from fdd_utils import run_identity

    if args.selfcheck:
        class _Broken(unittest.TestCase):
            def test_must_fail(self):
                self.assertTrue(False, "deliberate")
        module = type(sys)("broken_suite")
        module._Broken = _Broken
        with run_identity.offline_provider_block():
            report = run_suite("broken_suite", module)
        caught = report["status"] == "FAIL" and report["tests"] == 1
        print("selfcheck:", "the runner reports a failing suite as FAIL" if caught else "RUNNER DID NOT CATCH A FAILURE")
        return 0 if caught else 1

    wanted = args.only or SUITES
    skipped_names: list = []
    if args.affected and not args.full:
        why = _impact().affected(wanted)
        chosen = [n for n in wanted if n in why or n in ALWAYS]
        skipped_names = [n for n in wanted if n not in chosen]
        print(f"affected: {len(chosen)} of {len(wanted)} suites run, {len(skipped_names)} skipped (nothing they ran has changed)")
        for n in chosen:
            print(f"  run  {n:34s} {', '.join(why[n]) if n in why else '(always)'}")
        wanted = chosen
    jobs = min(8, os.cpu_count() or 4) if args.jobs == 0 else max(1, args.jobs)
    run_baseline = bool(args.baseline)
    if run_baseline and args.affected and not args.full and not _impact().stale_reasons(f"baseline-{args.baseline}"):
        print(f"baseline {args.baseline}: not run, nothing it ran has changed since it was identical")
        run_baseline = False
    flaky: list = []
    baseline_report = None
    wall = time.perf_counter()
    if jobs > 1 or args.record or args.affected or run_baseline:
        reports, tried, flaky, baseline_report = run_parallel(wanted, jobs, record=args.record or args.affected,
                                                              baseline=args.baseline if run_baseline else "", shard_target=args.shard_target,
                                                              load_cache=not args.no_load_cache)
        attempts = tried
    else:
        reports = []
        with run_identity.offline_provider_block() as attempts:
            for name in wanted:
                reports.append(run_suite(name))
    wall = time.perf_counter() - wall
    ok = all(r["status"] == "PASS" for r in reports) and not attempts and (baseline_report is None or baseline_report["status"] == "PASS")
    from fdd_utils.run_identity import file_sha256
    summary = {
        "ok": ok,
        "revision": _revision(),
        "versions": versions(),
        "sources": {Path(f).name: file_sha256(f) for f in args.fingerprint},
        "limits": [
            "no provider is configured on the machine that produced this report: model behaviour is not covered",
            "policies in the controller and flow suites are scripted; they test the harness, not a model",
            "python-pptx only: real PowerPoint (custom XML part, tags, line breaks) was not run",
        ],
        "provider_call_attempts": list(attempts),
        "suites": reports,
        "skipped_as_unaffected": skipped_names,
        "flaky_under_load": flaky,
        "baseline": baseline_report,
        "wall_seconds": round(wall, 1),
        "total_tests": sum(r["tests"] for r in reports),
    }
    for r in reports:
        mark = {"PASS": "ok  ", "MISSING": "miss", "NO_TESTS": "none", "FAIL": "FAIL"}[r["status"]]
        skipped = f"  ({r['skipped']} SKIPPED: needs material this machine run did not name)" if r.get("skipped") else ""
        cut = f"  in {r['shards']} processes" if r.get("shards") else ""
        print(f"{mark} {r['suite']:34s} {r['tests']:3d} test(s)  {r['seconds']:6.2f}s{cut}{skipped}")
        for note in r.get("notes") or []:
            print(f"       {note}")
        for item in r["failures"] + r["errors"]:
            print(f"       x {item['test']}: {item['message']}")
    for name in flaky:
        first = next((r for r in reports if r["suite"] == name), {}).get("first_failure", "")
        print(f"FLAKY under load: {name} failed while other suites ran and passed alone ({first})")
    if baseline_report is not None:
        print(f"{'ok  ' if baseline_report['status'] == 'PASS' else 'FAIL'} baseline {baseline_report['label']}  {baseline_report['seconds']:6.1f}s")
        for line in baseline_report["tail"]:
            print(f"       {line}")
        if baseline_report["status"] != "PASS":
            for line in baseline_report["log"][-25:]:
                print(f"       | {line}")
    print(f"provider calls attempted: {len(attempts)}")
    print(f"wall {wall:.0f} s")
    print(f"{'ALL GREEN' if ok else 'NOT GREEN'}: {summary['total_tests']} test(s), revision {summary['revision']}"
          + (f", {len(flaky)} suite(s) only green on a second try alone ({', '.join(flaky)})" if flaky and ok else ""))
    if args.json:
        Path(args.json).write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
