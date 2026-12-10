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
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import subprocess
import os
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


def run_suite(name: str, module=None) -> dict:
    module = module or _load(name)
    if module is None:
        return {"suite": name, "status": "MISSING", "tests": 0, "failures": [], "errors": [], "seconds": 0.0}
    suite = unittest.defaultTestLoader.loadTestsFromModule(module)
    # utf-8 on purpose: the default is the Windows code page (cp1252), which cannot hold the Chinese in a failure message and would crash the runner
    stream = open(os.devnull, "w", encoding="utf-8", errors="replace")
    started = time.perf_counter()
    result = unittest.TextTestRunner(stream=stream, verbosity=0).run(suite)
    stream.close()
    failed = [t.id() for t, _ in result.failures] + [t.id() for t, _ in result.errors]
    return {
        "suite": name,
        "status": "PASS" if result.wasSuccessful() and result.testsRun else ("NO_TESTS" if not result.testsRun else "FAIL"),
        "tests": result.testsRun,
        "skipped": len(result.skipped),
        "failures": [{"test": t.id(), "message": m.strip().splitlines()[-1][:300]} for t, m in result.failures],
        "errors": [{"test": t.id(), "message": m.strip().splitlines()[-1][:300]} for t, m in result.errors],
        "failed_ids": failed,
        "seconds": round(time.perf_counter() - started, 2),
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


def _run_child(name: str, record: bool, json_path: str) -> int:
    """One suite in this process, for the parent of --jobs: its report goes to json_path, its record to the map when it passed."""
    recorder = _impact().Recorder().start() if record else None     # first, so what fdd_utils runs at import is part of the record
    from fdd_utils import run_identity
    with run_identity.offline_provider_block() as attempts:
        report = run_suite(name)
    snapshot = recorder.stop() if recorder else None
    if snapshot is not None and report["status"] == "PASS" and not attempts:
        _impact().write_record(name, dict(snapshot, seconds=report["seconds"], tests=report["tests"]))
    Path(json_path).write_text(json.dumps({"report": report, "attempts": list(attempts)}), encoding="utf-8")
    return 0


def _start_child(name: str, record: bool, workdir: Path):
    out = workdir / f"{name}.json"
    log = open(workdir / f"{name}.log", "w", encoding="utf-8", errors="replace")
    cmd = [sys.executable, str(HERE / "migration_checks.py"), "--child", name, "--json", str(out)] + (["--record"] if record else [])
    return subprocess.Popen(cmd, stdout=log, stderr=subprocess.STDOUT, cwd=str(ROOT)), out, log


def _read_child(out: Path) -> tuple:
    try:
        data = json.loads(out.read_text(encoding="utf-8"))
        return data["report"], data.get("attempts", [])
    except (OSError, ValueError, KeyError):
        return None, []


def run_parallel(names: list, jobs: int, record: bool) -> tuple:
    """([report, ...] in the order of `names`, [provider call attempts], [names that failed under load and passed alone])."""
    import tempfile
    reports: dict = {}
    attempts: list = []
    flaky: list = []
    impact = _impact()

    def weight(name):                                    # the slowest first, so the last suite does not start when the others are done
        record_ = impact.read_record(name)
        return -(record_.get("seconds", 60) if record_ else 60)

    with tempfile.TemporaryDirectory() as tmp:
        workdir = Path(tmp)
        queue = sorted(names, key=weight)
        running: list = []
        while queue or running:
            while queue and len(running) < jobs:
                name = queue.pop(0)
                proc, out, log = _start_child(name, record, workdir)
                running.append((name, proc, out, log))
            time.sleep(0.2)
            for item in list(running):
                name, proc, out, log = item
                if proc.poll() is None:
                    continue
                running.remove(item)
                log.close()
                report, tried = _read_child(out)
                if report is None:
                    tail = (workdir / f"{name}.log").read_text(encoding="utf-8", errors="replace").strip().splitlines()[-1:] or [""]
                    report = {"suite": name, "status": "FAIL", "tests": 0, "failures": [], "seconds": 0.0, "skipped": 0,
                              "errors": [{"test": name, "message": "the suite's process ended without a report: " + tail[0][:200]}]}
                reports[name] = report
                attempts += tried
        for name in [n for n in names if reports[n]["status"] not in ("PASS", "MISSING")]:       # once more alone, with the machine to itself
            first = reports[name]
            proc, out, log = _start_child(name, record, workdir)
            proc.wait()
            log.close()
            again, tried = _read_child(out)
            if again is not None and again["status"] == "PASS":
                again["first_failure"] = (first["failures"] + first["errors"] or [{"message": "?"}])[0]["message"][:160]
                reports[name] = again
                flaky.append(name)
                attempts += tried
    return [reports[n] for n in names], attempts, flaky


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json", default=None, metavar="PATH", help="write the machine-readable report here")
    ap.add_argument("--only", nargs="*", default=None, help="run just these suites")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--selfcheck", action="store_true")
    ap.add_argument("--jobs", type=int, default=1, help="run this many suites at once, each in its own process")
    ap.add_argument("--record", action="store_true", help="write what each passing suite ran into the impact map (one process per suite)")
    ap.add_argument("--affected", action="store_true", help="run only the suites the impact map says a change can reach")
    ap.add_argument("--full", action="store_true", help="with --affected: run everything")
    ap.add_argument("--child", default=None, help=argparse.SUPPRESS)
    ap.add_argument("--fingerprint", nargs="*", default=[], metavar="FILE",
                    help="record the sha256 of these workbooks in the report (the sources a real-data suite ran against)")
    args = ap.parse_args()

    if args.list:
        for name in SUITES:
            print(name, "(present)" if (HERE / f"{name}.py").exists() else "(not yet written)")
        return 0

    if args.child:
        return _run_child(args.child, args.record, args.json)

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
    jobs = max(1, args.jobs)
    flaky: list = []
    if jobs > 1 or args.record or args.affected:
        reports, tried, flaky = run_parallel(wanted, jobs, record=args.record or args.affected)
        attempts = tried
    else:
        reports = []
        with run_identity.offline_provider_block() as attempts:
            for name in wanted:
                reports.append(run_suite(name))
    ok = all(r["status"] == "PASS" for r in reports) and not attempts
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
        "total_tests": sum(r["tests"] for r in reports),
    }
    for r in reports:
        mark = {"PASS": "ok  ", "MISSING": "miss", "NO_TESTS": "none", "FAIL": "FAIL"}[r["status"]]
        skipped = f"  ({r['skipped']} SKIPPED: needs material this machine run did not name)" if r.get("skipped") else ""
        print(f"{mark} {r['suite']:34s} {r['tests']:3d} test(s)  {r['seconds']:6.2f}s{skipped}")
        for item in r["failures"] + r["errors"]:
            print(f"       x {item['test']}: {item['message']}")
    for name in flaky:
        first = next((r for r in reports if r["suite"] == name), {}).get("first_failure", "")
        print(f"FLAKY under load: {name} failed while other suites ran and passed alone ({first})")
    print(f"provider calls attempted: {len(attempts)}")
    print(f"{'ALL GREEN' if ok else 'NOT GREEN'}: {summary['total_tests']} test(s), revision {summary['revision']}")
    if args.json:
        Path(args.json).write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
