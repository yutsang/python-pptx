"""The command line of FDD Agent 2.0.

    python -m fdd_utils check                       the product folder, its configuration and its imports (no model call)
    python -m fdd_utils models                      the models config.yml offers
    python -m fdd_utils demo                        a synthetic databook, written up by the offline analyst, exported (no model call, no key)
    python -m fdd_utils demo --model KEY            the same synthetic databook written up by a real model: the first paid trial (docs/ACCEPTANCE.md)
    python -m fdd_utils inspect  WORKBOOK           entities, Financials sheets and language of a workbook, and whose its tables are
    python -m fdd_utils run      WORKBOOK --entity NAME [--model KEY] ...      the agent writes the report and the deck is exported
    python -m fdd_utils continue SESSION [--sections AR,AP] [--instructions "..."]   go on with a session, or rewrite the sections named
    python -m fdd_utils export   SESSION [--out deck.pptx]                     the deck of a session as it stands (no model call)
    python -m fdd_utils sessions                    the saved sessions
    python -m fdd_utils trace    SESSION            the tool trace of a session, one line per call
    python -m fdd_utils review   SESSION            what a run did: provider, tokens, tools, refusals, cites, layout rounds; known answers on the synthetic databook
    python -m fdd_utils remark   SESSION SECTION "text" [--flag]               a person's remark on a section

`run` and `continue` call the model chosen (config.yml's default unless --model says otherwise), and so does `demo` when --model names one.
Everything else is free."""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional


def _say(text: str = "") -> None:
    try:
        print(text, flush=True)
    except UnicodeEncodeError:                                               # a console that cannot print a character still gets the line
        print(text.encode("ascii", "replace").decode("ascii"), flush=True)


class _Progress:
    """One bar for a run: how many sections are dealt with, and what the agent is doing now. Falls back to a line per tool call without tqdm."""

    def __init__(self, session: Any, quiet: bool = False):
        self.session, self.quiet, self.bar = session, quiet, None
        self.total = len(session.report.sections)
        if not quiet:
            try:
                from tqdm import tqdm
                self.bar = tqdm(total=self.total, desc="starting", unit="section", dynamic_ncols=True, file=sys.stderr)
            except Exception:                                                # noqa: BLE001
                self.bar = None

    def __call__(self, event: Dict[str, Any]) -> None:
        if self.quiet:
            return
        if event.get("type") == "wait" and self.bar is not None:
            self.bar.set_description(f"next request in {event['seconds']:.0f} s")
        elif event.get("type") == "wait":
            _say(f"  next request in {event['seconds']:.0f} s: {event['why']}")
        if event.get("type") == "tool":
            done = sum(1 for s in self.session.report.sections.values() if s.dealt_with())
            label = f"turn {event['turn']} {event['tool']}" + (f" {event['section']}" if event.get("section") else "") + ("" if event.get("ok") else f" (refused: {event.get('code')})")
            if self.bar is not None:
                self.bar.n = min(done, self.total)
                self.bar.set_description(label[:60])
                self.bar.refresh()
            else:
                _say(f"  {label}   [{done}/{self.total} sections]")

    def close(self) -> None:
        if self.bar is not None:
            self.bar.close()


def _provider_line() -> str:
    """What this process asked of a model provider, as one line an acceptance run can read: an offline run ends with 0 sent."""
    from . import offline
    totals = offline.totals()
    return f"provider requests this process: {totals['attempted']} attempted, {totals['sent']} sent"


def _print_outcome(session: Any, outcome: Dict[str, Any], exported: Optional[Dict[str, Any]]) -> None:
    from . import offline, product
    info = product.summary(session)
    _say("")
    _say(f"session        {info['id']}")
    _say(f"model          {info['model']}  ({info.get('protocol') or '-'} tool calls)")
    _say(f"run ended      {outcome.get('status')}: {outcome.get('why')}")
    budget = info.get("budget") or {}
    _say(f"spent          {budget.get('calls', 0)} model calls, {budget.get('prompt_tokens', 0) + budget.get('completion_tokens', 0):,} tokens, {budget.get('seconds', 0):.0f}s; "
         f"{info['tool_calls']} tool calls")
    written = sum(1 for v in info["sections"].values() if v == "written")
    left = sum(1 for v in info["sections"].values() if str(v).startswith("left"))
    _say(f"sections       {written} written, {left} left by the agent, {len(info['sections']) - written - left} not dealt with (of {len(info['sections'])})")
    if exported:
        delivery = exported["delivery"]
        _say(f"delivery       {delivery['status']}")
        counts: Dict[str, int] = {}
        for finding in delivery.get("findings") or []:
            counts[f"{finding['severity']}:{finding['code']}"] = counts.get(f"{finding['severity']}:{finding['code']}", 0) + 1
        for key in sorted(counts):
            _say(f"  {counts[key]:>3} x {key}")
        _say(f"deck           {exported['deck']}")
        _say(f"lineage        {exported['lineage']}")
    _say(f"session folder {info['folder']}")
    _say(_provider_line())


def _import_everything(left_over: tuple = ()) -> tuple:
    """(how many modules of the package import, [(module, why not)]). The page's modules need streamlit; without it they are named, not failed. A file left
    over from an earlier version is not imported: nothing here uses it."""
    import importlib
    import pkgutil
    import fdd_utils
    done, failed = 0, []
    for info in pkgutil.walk_packages(fdd_utils.__path__, "fdd_utils."):
        if info.name.split(".", 1)[1].replace(".", "/") + ("/__init__" if info.ispkg else "") + ".py" in left_over or info.name == "fdd_utils.__main__":
            continue
        try:
            importlib.import_module(info.name)
            done += 1
        except ModuleNotFoundError as exc:
            if exc.name == "streamlit" and info.name.startswith("fdd_utils.ui"):
                continue
            failed.append((info.name, f"{type(exc).__name__}: {exc}"))
        except Exception as exc:                                             # noqa: BLE001
            failed.append((info.name, f"{type(exc).__name__}: {exc}"))
    return done, failed


def cmd_check(args: argparse.Namespace) -> int:
    from . import offline, own_packages, paths, product, usage_ledger, version
    from .runtime.budget import Budget
    _say(f"FDD Agent {version.__version__}  code {version.code_fingerprint()}")
    _say(f"python         {sys.version.split()[0]} on {sys.platform}")
    _say(f"product folder {paths.home()}")
    problems = 0
    for name in ("pandas", "openpyxl", "pptx", "yaml", "streamlit", "openai", "httpx", "tqdm"):
        try:
            module = __import__(name)
            _say(f"  {name:<10} {getattr(module, '__version__', 'ok')}")
        except Exception as exc:                                             # noqa: BLE001
            needed = name in ("pandas", "openpyxl", "pptx", "yaml")
            problems += 1 if needed else 0
            _say(f"  {name:<10} MISSING ({type(exc).__name__}){'' if needed else '  (needed for: ' + {'streamlit': 'the page', 'openai': 'a real model', 'httpx': 'a real model', 'tqdm': 'the progress bar'}[name] + ')'}")
    if own_packages.fault():
        problems += 1
        _say(f"  PROBLEM: {own_packages.fault()}")
    left_over = version.left_over()
    if left_over:                                                            # a copy laid over an older one keeps the files the newer one no longer has
        _say(f"left over      {len(left_over)} file(s) of an earlier version, which nothing here uses. Without them the code is {version.code_fingerprint(left_over)}. Delete them:")
        for name in left_over[:12]:
            _say(f"  {paths.PACKAGE / name}")
        if len(left_over) > 12:
            _say(f"  and {len(left_over) - 12} more: the folder holds another version's files. Take {paths.PACKAGE.name}/ away, put the new one there, and put config.yml, "
                 "template.pptx and data/ back into it")
    imported, failed = _import_everything(left_over)
    _say(f"imports        {imported} modules of fdd_utils imported" + (f", {len(failed)} FAILED" if failed else ""))
    for name, why in failed:
        _say(f"  PROBLEM: {name}: {why}")
    problems += len(failed)
    config_path = paths.config_path()
    _say(f"config         {config_path}  ({'found' if config_path.exists() else 'not there: copy config.example.yml to config.yml and fill in a provider'})")
    try:
        for choice in product.model_choices(command_line=True):
            _say(f"  model  {choice['key']:<36} {'ready' if choice['ready'] else 'NOT CONFIGURED'}   {choice['label']}")
        _say(f"  a new report starts on: {product.default_model()}")
        config = product.load_config()
        from .ai.client import tls_is_off
        unchecked = [name for name, block in config.items() if isinstance(block, dict) and tls_is_off(block)]
        if unchecked:
            _say(f"  the certificate of the service is NOT checked for: {', '.join(unchecked)}  (verify_tls: false in config.yml)")
        own, room, most = config.get("agent") or {}, Budget.from_config(config), product.request_limits(config)
        kept = [f"budget.{name}" for name in own.get("budget") or {}] + [name for name in ("context_tokens", "tokens_per_minute") if own.get(name)]
        _say(f"  a report may use {room.max_calls} model calls, {room.max_tokens:,} tokens, {room.max_seconds / 60:.0f} minutes; one request up to {most['context_limit']:,} tokens, "
             f"{most['per_minute']:,} in any minute  ({'config.yml sets ' + ', '.join(kept) if kept else 'config.yml sets none of these'})")
    except product.ProductError as exc:
        problems += 1
        _say(f"  PROBLEM: {exc}")
    template = paths.template_path()
    _say(f"template       {template}  ({'found' if template.exists() else 'not there: decks are drawn on the plain stand-in and say so'})")
    try:
        for folder in (paths.sessions_dir(), paths.uploads_dir(), paths.output_dir(), paths.logs_dir()):
            (folder / ".write_test").write_text("", encoding="utf-8")
            (folder / ".write_test").unlink()
        _say(f"data           {paths.data_dir()}  (sessions, output, uploads, logs: can be written)")
    except OSError as exc:
        problems += 1
        _say(f"  PROBLEM: {paths.data_dir()} cannot be written ({type(exc).__name__}: {exc}): whoever runs the page needs the right to write there")
    secret = usage_ledger.admin_secret()
    _say("usage and logs " + ("to be had from the page with the code of the day (python -m fdd_utils admin-code)" if secret else "not to be had from the page: config.yml has no API key and no admin.unlock_secret"))
    _say(f"offline switch {'ON (FDD_AGENTIC_OFFLINE=1: no provider can be called)' if offline.offline() else 'off'}")
    _say("check passed" if not problems else f"check found {problems} problem(s)")
    return 0 if not problems else 1


def cmd_admin_code(args: argparse.Namespace) -> int:
    from . import product, usage_ledger
    secret = usage_ledger.admin_secret(product.load_config())
    if not secret:
        _say("config.yml has no API key and no admin.unlock_secret, so there is no code")
        return 1
    _say(usage_ledger.admin_code(secret))
    return 0


def cmd_models(args: argparse.Namespace) -> int:
    from . import product
    for choice in product.model_choices(command_line=True):
        _say(f"{choice['key']:<40} {'ready' if choice['ready'] else 'not configured':<16} {choice['label']}")
    _say(f"default: {product.default_model()}")
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    from . import product
    info = product.open_workbook(args.workbook)
    info["titled"] = product.names_in(args.workbook)
    _say(json.dumps(info, ensure_ascii=False, indent=1))
    return 0


def _run_and_export(session: Any, args: argparse.Namespace, *, sections: Optional[List[str]] = None, instructions: Optional[str] = None) -> int:
    from . import product
    from .runtime.budget import Budget
    config = product.load_config()
    budget = Budget.from_config(config)
    if getattr(args, "max_calls", None):
        budget.max_calls = int(args.max_calls)
    model = args.model or product.default_model(config)
    _say(f"model: {model}" + ("  (the offline scripted analyst: no model is called)" if model == product.OFFLINE_DEMO else "  (a paid run on a real model)"))
    progress = _Progress(session, quiet=bool(getattr(args, "quiet", False)))
    try:
        outcome = product.run_report(session, model=model, sections=sections, instructions=instructions, budget=budget, on_event=progress)
    except KeyboardInterrupt:
        product.cancel(session)
        outcome = {"status": "cancelled", "why": "stopped from the keyboard"}
        session.outcome = dict(outcome)
        session.save()
    finally:
        progress.close()
    exported = None
    if not getattr(args, "no_export", False):
        exported = product.export_report(session, getattr(args, "out", None), template=getattr(args, "template", None))
    _print_outcome(session, outcome, exported)
    return 0 if outcome.get("status") == "submitted" else 2


def cmd_run(args: argparse.Namespace) -> int:
    from . import product
    own = None if args.own is None else [n for n in args.own if n.strip().lower() != "none"]
    session = product.start_report(args.workbook, entity=args.entity or "", own=own, sheet=args.sheet, financials_from=args.financials_from,
                                   financials_sheet=args.financials_sheet, language=args.language, project=args.project or "",
                                   include_bridges=not args.no_bridges, instructions=args.instructions or "", template=args.template)
    _say(f"read {os.path.basename(args.workbook)}: {len([s for s in session.report.sections.values() if s.kind == 'account'])} accounts, "
         f"{len(session.report.sections)} sections, language {session.language}")
    return _run_and_export(session, args)


def cmd_continue(args: argparse.Namespace) -> int:
    from . import product
    session = product.open_report(args.session)
    sections = [s.strip() for s in (args.sections or "").split(",") if s.strip()] or None
    return _run_and_export(session, args, sections=sections, instructions=args.instructions)


def cmd_export(args: argparse.Namespace) -> int:
    from . import offline, product
    session = product.open_report(args.session, read_only=True)
    exported = product.export_report(session, args.out, template=args.template)
    _say(f"delivery  {exported['status']}")
    _say(f"deck      {exported['deck']}")
    _say(f"lineage   {exported['lineage']}")
    _say(_provider_line())
    return 0


def cmd_sessions(args: argparse.Namespace) -> int:
    from . import product
    rows = product.list_sessions(args.limit)
    if not rows:
        _say("no saved session")
    for row in rows:
        _say(f"{row['id']:<26} {str(row.get('saved') or ''):<20} {str(row.get('outcome') or '-'):<14} {str(row.get('model') or '-'):<28} {row.get('workbook')}  {row.get('entity')}")
    return 0


def cmd_trace(args: argparse.Namespace) -> int:
    from . import product
    session = product.open_report(args.session, read_only=True)
    for run in session.runs:
        _say(f"run: {run.get('model')} ({run.get('protocol')}), {run.get('started')} -> {run.get('ended')}: {run.get('status')} ({run.get('why')}); "
             f"{run.get('turns')} turns, {run.get('tool_calls')} tool calls, {run.get('format_errors')} unreadable replies")
    for line in product.trajectory(session):
        _say(line)
    if args.full:
        _say("")
        _say(f"every turn and every tool result in full: {session.folder / 'events.jsonl'}")
    return 0


def cmd_remark(args: argparse.Namespace) -> int:
    from . import product
    session = product.open_report(args.session)
    remark = product.add_remark(session, args.section, args.text, flag=args.flag)
    _say(f"remark kept on {args.section}: {remark['text']}")
    return 0


def cmd_demo(args: argparse.Namespace) -> int:
    """The synthetic databook, written up. With no --model the offline analyst writes it and nothing is called. With --model a real model writes
    it: a paid run on made-up figures whose answers are known, which is what the first trial of a model is held against (`review`)."""
    from . import paths, product
    from .demo.databook import ENTITY, build_demo_databook
    out = Path(args.out) if args.out else paths.output_dir()
    out.mkdir(parents=True, exist_ok=True)
    variant = int(getattr(args, "variant", 0) or 0)
    book = out / ("demo-databook.xlsx" if not variant else f"demo-databook-v{variant}.xlsx")
    build_demo_databook(str(book), variant=variant)
    _say(f"synthetic databook: {book}")
    session = product.start_report(str(book), entity=ENTITY, language=args.language, include_bridges=True, instructions=getattr(args, "instructions", None) or "")
    real = bool(getattr(args, "model", None)) and args.model != product.OFFLINE_DEMO
    args.model = args.model if real else product.OFFLINE_DEMO
    args.no_export, args.template = False, None
    args.out = str(out / (f"trial-{session.id}.pptx" if real else "demo-report.pptx"))
    code = _run_and_export(session, args)
    if real:
        _say(f"what the run did, against the known answers of this databook (free):  python -m fdd_utils review {session.id}")
    return code


def cmd_review(args: argparse.Namespace) -> int:
    from . import paths, product, review
    which = args.session
    if not which:                                                            # nothing named: the session saved last, which is the one just tried
        rows = product.list_sessions(1)
        if not rows:
            _say(f"no saved session under {paths.sessions_dir()}: run a report first (the page, or `demo`)")
            for row in product.page_errors():
                _say(f"stopped   the page, {row.get('where')} ({row.get('t')}): {row.get('error')}")
            return 1
        which = rows[0]["id"]
    session = product.open_report(which, read_only=True)
    seen = review.facts(session, price=(float(args.price[0]), float(args.price[1])) if args.price else None)
    if args.json:
        _say(json.dumps(seen, ensure_ascii=False, indent=1, default=str))
        return 0
    lines = review.lines(seen)
    for line in lines:
        _say(line)
    _say(_provider_line())
    try:                                                                     # the same lines as a UTF-8 file: a console is a poor place to copy from
        kept = paths.output_dir() / f"review-{session.id}.txt"
        kept.write_text("\n".join(lines) + "\n", encoding="utf-8")
        _say(f"saved     {kept}")
    except OSError as exc:
        _say(f"saved     nowhere ({type(exc).__name__}: {exc})")
    return 0


def tool_lines(markdown: bool = False) -> List[str]:
    """The agent's tools as the registry holds them: name, kind, what the model is told, the arguments. docs/TOOLS.md is this, in markdown."""
    from .tools import build_registry
    registry = build_registry()
    out: List[str] = []
    for tool in registry.tools.values():
        kind = tool.kind + (", hands the report over" if tool.hands_over else "")
        properties = (tool.parameters or {}).get("properties") or {}
        required = set((tool.parameters or {}).get("required") or [])
        if markdown:
            out += [f"### `{tool.name}`", "", f"*{kind}*", "", tool.description.strip(), ""]
        else:
            out += [f"{tool.name}  [{kind}]", f"    {tool.description.strip()}"]
        for name, spec in properties.items():
            about = str(spec.get("type") or "") + (" " + "/".join(str(x) for x in spec["enum"]) if spec.get("enum") else "")
            text = str(spec.get("description") or "").strip()
            mark = ", required" if name in required else ""
            out.append((f"- `{name}` ({about}{mark})" + (f": {text}" if text else "")) if markdown else f"      {name} ({about}{mark})" + (f": {text}" if text else ""))
        out.append("")
    return out


def cmd_tools(args: argparse.Namespace) -> int:
    for line in tool_lines(markdown=bool(args.markdown)):
        _say(line)
    return 0


def cmd_demo_databook(args: argparse.Namespace) -> int:
    from .demo.databook import build_demo_databook
    path = build_demo_databook(str(args.path))
    _say(f"synthetic databook: {path}")
    _say("entity: Harbour Ridge Logistics   (made-up figures: upload it on the page, or  python -m fdd_utils run <it> --entity \"Harbour Ridge Logistics\")")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="python -m fdd_utils", description="FDD Agent 2.0: one agent writes a due diligence report from a databook.")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("check", help="the product folder, its configuration and its imports").set_defaults(func=cmd_check)
    sub.add_parser("models", help="the models config.yml offers").set_defaults(func=cmd_models)
    sub.add_parser("admin-code", help="the code of the day: saved as a .txt and uploaded to a server's page, it gives that server's usage and logs").set_defaults(func=cmd_admin_code)
    p = sub.add_parser("demo", help="a synthetic databook written up by the offline analyst (no model, no key); with --model, by a real model (paid)")
    p.add_argument("--out", help="folder for the databook and the deck (default: fdd_utils/data/output)")
    p.add_argument("--language", choices=["Eng", "Chn"], default="Eng")
    p.add_argument("--model", help="a key of `models`: a real model writes the synthetic databook (a paid run). Default: the offline analyst, free")
    p.add_argument("--max-calls", type=int, help="model calls the run may use (default: agent.budget.model_calls)")
    p.add_argument("--variant", type=int, choices=[0, 1], default=0, help="which of the two synthetic databooks (the planted answers differ)")
    p.add_argument("--instructions", help="what you want from this report, in words; shown to the agent as yours")
    p.add_argument("--quiet", action="store_true")
    p.set_defaults(func=cmd_demo)
    p = sub.add_parser("demo-databook", help="write the synthetic databook to a file (made-up figures, for trying the page)")
    p.add_argument("path")
    p.set_defaults(func=cmd_demo_databook)
    p = sub.add_parser("tools", help="the agent's tools, as the registry holds them")
    p.add_argument("--markdown", action="store_true")
    p.set_defaults(func=cmd_tools)
    p = sub.add_parser("inspect", help="entities, Financials sheets and language of a workbook")
    p.add_argument("workbook")
    p.set_defaults(func=cmd_inspect)
    p = sub.add_parser("run", help="the agent writes the report; the deck is exported")
    p.add_argument("workbook")
    p.add_argument("--entity", required=True, help="the entity the report is about, as the databook names it")
    p.add_argument("--own", action="append", metavar="NAME", help="a name the workbook's tables are titled with that is this report's (once for each, or none): needed "
                                                                 "when they are titled for several (`inspect` lists them)")
    p.add_argument("--sheet", help="the Financials sheet (default: found by the reader)")
    p.add_argument("--financials-from", help="a roll-up workbook that holds the Financials, when this databook has none")
    p.add_argument("--financials-sheet", help="the sheet of the roll-up workbook")
    p.add_argument("--model", help="a key of `models` (default: config.yml's default)")
    p.add_argument("--language", choices=["Eng", "Chn"], help="report language (default: the databook's)")
    p.add_argument("--project", help="project name for the page titles")
    p.add_argument("--no-bridges", action="store_true", help="leave out the QoE and NAV pages")
    p.add_argument("--instructions", help="what you want from this report, in words; shown to the agent as yours")
    p.add_argument("--template", help="a deck template other than fdd_utils/template.pptx")
    p.add_argument("--out", help="where the deck goes (default: fdd_utils/data/output/<workbook>-<session>.pptx)")
    p.add_argument("--max-calls", type=int, help="model calls this run may use (default: agent.budget.model_calls)")
    p.add_argument("--no-export", action="store_true")
    p.add_argument("--quiet", action="store_true")
    p.set_defaults(func=cmd_run)
    p = sub.add_parser("continue", help="go on with a session, or rewrite the sections named")
    p.add_argument("session", help="a session id, or its folder")
    p.add_argument("--sections", help="comma separated: only these (and their summary) may change")
    p.add_argument("--instructions", help="what you want changed, in words")
    p.add_argument("--model")
    p.add_argument("--template")
    p.add_argument("--out")
    p.add_argument("--max-calls", type=int)
    p.add_argument("--no-export", action="store_true")
    p.add_argument("--quiet", action="store_true")
    p.set_defaults(func=cmd_continue)
    p = sub.add_parser("export", help="the deck of a session as it stands (no model call)")
    p.add_argument("session")
    p.add_argument("--out")
    p.add_argument("--template")
    p.set_defaults(func=cmd_export)
    p = sub.add_parser("sessions", help="the saved sessions")
    p.add_argument("--limit", type=int, default=30)
    p.set_defaults(func=cmd_sessions)
    p = sub.add_parser("trace", help="the tool trace of a session")
    p.add_argument("session")
    p.add_argument("--full", action="store_true")
    p.set_defaults(func=cmd_trace)
    p = sub.add_parser("review", help="what a run did, read from its session: provider, tokens, tools, refusals, cites, layout rounds (no model call)")
    p.add_argument("session", nargs="?", help="a session id, or its folder (default: the session saved last)")
    p.add_argument("--price", nargs=2, type=float, metavar=("IN", "OUT"), help="what a million prompt and a million completion tokens cost, to print the cost")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_review)
    p = sub.add_parser("remark", help="a person's remark on a section")
    p.add_argument("session")
    p.add_argument("section")
    p.add_argument("text")
    p.add_argument("--flag", action="store_true", help="the delivery says a person wants this section looked at")
    p.set_defaults(func=cmd_remark)
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    from . import product
    try:
        from .console_guard import keep_console_running
        keep_console_running()
    except Exception:                                                        # noqa: BLE001 -- the guard is a comfort on Windows consoles, never a reason not to run
        pass
    args = build_parser().parse_args(argv)
    try:
        return int(args.func(args))
    except product.ProductError as exc:
        _say(f"cannot do that: {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
