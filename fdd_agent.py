#!/usr/bin/env python3
"""The evidence-grounded agent, from the command line: the whole databook, one account, a question, a returned deck.

    python fdd_agent.py book <databook> [--model P --model-name ID] [--limit N] [--session FILE] [--out DECK]   the whole databook   (model)
    python fdd_agent.py summary <databook>                        numerical summary, every figure traced     (free)
    python fdd_agent.py describe <databook> --account KEY [--shape] [--propose C,B]   where an account's figures come from, how its rows are grouped (free)
    python fdd_agent.py survey <databook> [--trail]   the Financials line by line: its tab, what is under it, where else the workbook speaks of it (free)
    python fdd_agent.py survey <databook> --ask [--steps 32] [--trail]   the same with a model choosing what to open, search, read and note (paid, up to 32 replies)
    python fdd_agent.py state <databook> [--json]   Python's first reading as the shared state: lines, bindings, the map of the workbook (free)
    python fdd_agent.py findings <databook> [--steps 24] [--survey]   step 4: the key findings from the Financials, an answer for every area (paid)
    python fdd_agent.py ask <databook> "question"                 investigate and answer, sources + states   (model)
    python fdd_agent.py edit <databook> --account KEY "instruction" [--export] [--out DECK]                  (model)
    python fdd_agent.py diff <databook> --baseline-deck DECK      what the sources changed since that deck   (free)
    python fdd_agent.py deck <databook> --deck RETURNED [--update --out DECK]   read a returned deck         (free)
    python fdd_agent.py strip DECK --out OUTSIDE                  the copy of a deck without its manifest    (free)

`book` is what the app does when a databook is loaded: every account in scope is written from its own evidence, every sentence is
checked against the workbook, the statements' summaries are written from the finished paragraphs, and one deck is exported (a sentence
the verifier refused is carried into it marked red or orange and named in the delivery decision). With --session the session is kept,
and the commands below continue from it.

One session, several turns (investigate -> follow up -> put it in the report -> accept -> export -> update a returned deck):

    python fdd_agent.py chat <databook> [--session FILE]                      interactive; /help lists the commands (model on free text)
    python fdd_agent.py ask <databook> "question" --session FILE              one turn, kept in the session file
    python fdd_agent.py report <databook> --session FILE [--request "..."] [--account KEY] [--export] [--out DECK]
                                                                              "put that in the report": no model call unless the wording changes
    python fdd_agent.py candidates <databook> --session FILE                  the drafts, what they replace, what changed, what is open  (free)
    python fdd_agent.py accept <databook> --session FILE --account KEY        the user accepts a draft                               (free)
    python fdd_agent.py export <databook> --session FILE [--out DECK]         write the deck from accepted drafts                    (free)
    python fdd_agent.py session show FILE                                     what a saved session holds, without loading the workbook (free)

A session file holds the workbook's figures and commentary: it is created only when --session is given, only at a path git
would not track, and never leaves the machine. Without --session nothing is kept after the command. (--base-run ID binds a session to
an archived pipeline run's commentary, for editing accounts of a deck that run made.)

`book`, `ask` and `edit` call a model. The rest read workbooks and decks and call no model.

--scripted FILE replaces the model with a JSON list of replies (one object per turn), for replaying a conversation offline.

Exit status: 0 the run finished (the deck is ready / answered / done / the free command succeeded); 2 it stopped without an acceptable
result (budget, no progress, a question for the user, an answer the verifier would not accept, a deck that is not ready); 1 an error.
The report names accounts and figures: keep it local.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from typing import Dict, List

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

RULE = "=" * 78
#: the model `book --pages-only` writes with unless --model says another: Flash, which the example config starts the app on (2026-12-15: two pages cost 0.02 yuan on it).
#: The provider must be configured here; if it is not, --dry-run says so before anything is spent.
PAGES_MODEL = ("dashscope", "dashscope_deepseek-v4-flash-0731")


class ScriptedModel:
    """Replays a list of replies; running out of them is an error the controller reports."""

    def __init__(self, replies):
        self.replies, self.calls = list(replies), 0

    def __call__(self, system, user, max_tokens):
        if self.calls >= len(self.replies):
            raise RuntimeError("the scripted conversation ran out of replies")
        reply = self.replies[self.calls]
        self.calls += 1
        content = reply if isinstance(reply, str) else json.dumps(reply, ensure_ascii=False)
        return {"content": content, "prompt_tokens": None, "completion_tokens": None}


def _session(args):
    from fdd_utils.agent.session import SourceSession
    return SourceSession.load(args.databook, entity=args.entity or "", sheet=args.sheet, financials_from=args.financials_from,
                              financials_sheet=args.financials_sheet, base_run=getattr(args, "base_run", None))


def _default_choice(args):
    """(provider, model id) this command writes with: --model / --model-name when given, else the model a new session of the app starts
    on (config.yml default.ai_provider and default.model, the dropdown's first choice when neither is set), else local. Without this
    the command wrote with `local` whatever the app's dropdown said."""
    if args.model:
        return args.model, args.model_name
    try:
        from fdd_utils.ai import default_model_choice_key, get_default_config_path, list_model_choices, load_yaml_config
        config = load_yaml_config(get_default_config_path())
        choices = list_model_choices(config)
        key = default_model_choice_key(config, choices)
        for choice in choices:
            if choice["key"] == key:
                return choice["model_type"], args.model_name or choice["model_name"]
    except Exception:                                                    # noqa: BLE001
        pass
    return "local", args.model_name


def _model(args, session):
    if args.scripted:
        with open(args.scripted, encoding="utf-8") as fh:
            return ScriptedModel(json.load(fh))
    from fdd_utils.agent.controller import AIClientModel
    model_type, model_name = _default_choice(args)
    return AIClientModel(model_type=model_type, model_name=model_name, language=session.language)


def _print_run(run, as_json: bool) -> int:
    if as_json:
        print(json.dumps(run.to_dict(), ensure_ascii=False, indent=2, default=str))
        return 0 if run.ok else 2
    print(RULE)
    print(f"{run.mode.upper()}  {run.request}")
    print(f"stop: {run.stop_reason}   tools: {' -> '.join(run.tool_path) or '(none)'}")
    print(RULE)
    if run.answer:
        print(run.answer.get("text") or run.answer.get("summary") or "")
        verification = run.answer.get("verification")
        if verification:
            print(f"\nverification: {verification['verified']} verified, {verification['inference']} marked as inference, {verification['failed']} failed")
        for source in run.answer.get("sources") or []:
            where = f"{source.get('sheet')}!row {source.get('row')}" if source.get("row") is not None else (source.get("sheet") or "")
            print(f"  [{source['ref']}] {source['account']} {source.get('period') or ''} {source.get('basis') or ''} {source.get('line') or ''}  {where}")
        for item in run.answer.get("unresolved") or []:
            print(f"  UNRESOLVED: {item}")
        for export in run.answer.get("exports") or []:
            print(f"  deck: {export['path']}  delivery: {export['delivery']['status']}  touched slides: {export['touched_slide_numbers']}")
    if run.question:
        print("QUESTION FOR YOU:", run.question)
    if run.report:
        r = run.report
        print("why it stopped:", r.get("why_stopped"))
        for g in r.get("gaps") or []:
            print("  open:", g)
        for n in r.get("next_steps") or []:
            print("  next:", n)
    u = run.usage
    print(f"\nmodel calls {u.get('model_calls')}  tokens est. {u.get('prompt_tokens_est')}+{u.get('completion_tokens_est')}"
          + (f"  provider reported {u.get('provider_prompt_tokens')}+{u.get('provider_completion_tokens')}" if u.get("provider_reported") else "  (provider reported none)")
          + f"  {u.get('seconds')}s")
    return 0 if run.ok else 2


def _work(args):
    from fdd_utils.agent.flag import agent_budget, agent_limits, agent_policy, parse_role
    from fdd_utils.agent.workspace import WorkSession
    model = None
    if getattr(args, "scripted", None):
        with open(args.scripted, encoding="utf-8") as fh:
            model = ScriptedModel(json.load(fh))
    extra = {}
    if getattr(args, "model", None):
        extra["model_type"] = args.model
    if getattr(args, "model_name", None):
        extra["model_name"] = args.model_name
    if getattr(args, "thinking", None):
        extra["thinking"] = args.thinking
    escalation = parse_role(args.escalation_model) if getattr(args, "escalation_model", None) else None
    overrides = dict(x.split("=", 1) for x in (getattr(args, "mapping_override", None) or []) if "=" in x) or None
    work = WorkSession.open(
        args.databook, session_path=getattr(args, "session", None), entity=args.entity or "", sheet=args.sheet,
        financials_from=args.financials_from, financials_sheet=args.financials_sheet, base_run=getattr(args, "base_run", None),
        mapping_overrides=overrides,
        model=model, budget=agent_budget(), limits=agent_limits(max_model_calls=getattr(args, "max_model_calls", None)),
        policy=agent_policy(mode=getattr(args, "routing", None)), escalation=escalation, **extra)
    if work.opening_notice:
        print("The workbook changed since this session was saved: " + work.opening_notice["summary"])
        for e in work.opening_notice["candidate_effects"]:
            print(f"  {e['account']}: {e['status']}" + (f" -- {'; '.join(e['reasons'])[:200]}" if e["reasons"] else ""))
    return work


def _print_turn(turn, as_json: bool = False) -> int:
    if as_json:
        print(json.dumps(turn.to_dict(), ensure_ascii=False, indent=2, default=str))
        return 0 if turn.ok else 2
    print(RULE)
    print(f"[{turn.n}] {turn.mode.upper()}  {turn.request}")
    print(f"stop: {turn.stop_reason}   tools: {' -> '.join(turn.tool_path) or '(none)'}")
    print(RULE)
    if turn.text:
        print(turn.text)
    if turn.verification:
        v = turn.verification
        print(f"\nverification: {v.get('verified')} verified, {v.get('inference')} marked as inference, {v.get('failed')} failed")
    for src in turn.sources:
        where = f"{src.get('sheet')}!row {src.get('row')}" if src.get("row") is not None else (src.get("sheet") or "")
        print(f"  [{src['ref']}] {src['account']} {src.get('period') or ''} {src.get('basis') or ''} {src.get('line') or ''}  {where}")
    for item in turn.unresolved:
        print(f"  UNRESOLVED: {item}")
    for note in turn.notes:
        print(f"  NOTE: {note}")
    if turn.question:
        print("QUESTION FOR YOU:", turn.question)
    if turn.report.get("why_stopped"):
        print("why it stopped:", turn.report["why_stopped"])
        for g in turn.report.get("gaps") or []:
            print("  open:", g)
    if turn.report.get("model_error"):
        print("model error:", turn.report["model_error"])
    for item in turn.report.get("promoted") or []:
        print(f"  draft for {item['account']}: {'validated' if item['ok'] else 'NOT validated (' + str(item.get('error')) + ')'}")
    export = turn.report.get("export")
    if export:
        _print_export(export)
    u = turn.usage or {}
    if u.get("model_calls") is not None and turn.mode != "promote":
        print(f"\nmodel calls {u.get('model_calls')}  tokens est. {u.get('prompt_tokens_est')}+{u.get('completion_tokens_est')}"
              + (f"  provider reported {u.get('provider_prompt_tokens')}+{u.get('provider_completion_tokens')}" if u.get("provider_reported") else "  (provider reported none)")
              + f"  {u.get('seconds')}s")
        for role, row in (u.get("by_role") or {}).items():
            print(f"  {role:<11} {row.get('model') or '?'}: {row['calls']} call(s), est. {row['prompt_est']}+{row['completion_est']}"
                  + (f", provider {row['provider_prompt']}+{row['provider_completion']}" if row.get("provider_prompt") else ", provider reported none"))
    routing = turn.report.get("routing") or {}
    if routing:
        print(f"routing: {routing.get('mode')}   stop class: {routing.get('stop_class')}   ended on: {routing.get('role_at_end')}")
        for e in routing.get("escalations") or []:
            print(f"  escalated at step {e['step']} to {e['model']}: {e['trigger']} ({', '.join(e['codes'])}); hand-off ~{e['handoff_tokens_est']} tokens")
    return 0 if turn.ok else 2


def _print_export(result: dict) -> None:
    if result.get("ok") is False and result.get("error") and not result.get("data"):
        print(f"  EXPORT REFUSED [{result['error']['code']}]: {result['error']['message']}")
        for step in ((result["error"].get("first_generation") or {}).get("steps") or []):
            print(f"    - {step['what']}\n      {step['command']}")
        return
    data = result.get("data") or {}
    err = result.get("error")
    print(f"  deck: {data.get('path')}   delivery: {(data.get('delivery') or {}).get('status')}   touched slides: {data.get('touched_slide_numbers')}"
          + (f"   [{err['code']}] {err['message'][:160]}" if err else ""))


def _print_candidates(views: list, unresolved: list) -> None:
    if not views:
        print("no drafts yet")
    for v in views:
        print(RULE)
        verif = v["verification"]
        print(f"{v['account']}  [{v['status'].upper()}]  from {v['origin']}{' (carried over a source change)' if v['carried'] else ''}   "
              f"{verif['verified']} verified, {verif['inference']} inference, {verif['failed']} failed, {verif['unverified']} unverified")
        if v["invalid_reason"]:
            print(f"  NO LONGER STANDS: {v['invalid_reason']}")
        print("  draft:   " + v["text"].replace("\n", "\n           "))
        if v["replaces"]:
            print("  replaces: " + v["replaces"][:400].replace("\n", "\n           "))
            print(f"  change:  {len(v['changes']['added'])} sentence(s) added, {len(v['changes']['removed'])} removed, {v['changes']['kept']} kept")
        else:
            print("  replaces: nothing (no commentary for this account in the base run)")
        for u in v["unresolved"]:
            print(f"  UNRESOLVED: {u}")
    shown = {x for v in views for x in v["unresolved"]}
    for u in unresolved:
        if u["message"] not in shown:
            print(f"  open ({u['from']}): {u['message']}")


def cmd_chat(args) -> int:
    from fdd_utils.agent import tools as T
    from fdd_utils.agent.workspace import classify_request
    work = _work(args)
    interactive = sys.stdin.isatty()
    st = work.status()
    print(f"session {st['id']}  {st['workbook']}  source version {st['source_version']}  base run: {st['base_run'] or 'none (export needs one)'}")
    print("free text asks (or, if it says 'put that in the report', makes a draft); /help for commands.")
    help_text = ("/ask Q   /edit [@ACCOUNT] INSTRUCTION   /report [REQUEST]   /candidates   /unresolved   /accept [ACCOUNT]   /unaccept ACCOUNT\n"
                 "/export [PATH]   /refresh   /deck PATH   /update PATH [OUT]   /status   /save [PATH]   /quit\n"
                 "/mapping ACCOUNT   /override ACCOUNT SHEET   /clear-override ACCOUNT   /overrides   (a mapping is yours to change; the model cannot)\n"
                 "/components ACCOUNT [PERIOD] [OFFSET]   /base-run RUN_ID   /first-deck   /books")
    while True:
        try:
            line = input("> " if interactive else "").strip()
        except EOFError:
            break
        if not line:
            continue
        if not interactive:
            print(f"> {line}")
        try:
            if not line.startswith("/"):
                line = ("/report " if classify_request(line) in ("report", "report_edit") else "/ask ") + line
            cmd, _, rest = line[1:].partition(" ")
            rest = rest.strip()
            if cmd in ("quit", "exit", "q"):
                break
            elif cmd == "help":
                print(help_text)
            elif cmd == "ask":
                _print_turn(work.ask(rest))
            elif cmd == "edit":
                account = ""
                if rest.startswith("@"):
                    account, _, rest = rest[1:].partition(" ")
                _print_turn(work.edit(rest, account))
            elif cmd == "report":
                _print_turn(work.report(rest))
                _print_candidates(work.candidates_view(), work.unresolved())
            elif cmd == "candidates":
                _print_candidates(work.candidates_view(), work.unresolved())
            elif cmd == "unresolved":
                for u in work.unresolved():
                    print(f"  ({u['from']}) {u['account'] or 'workbook'}: {u['message']}")
            elif cmd == "accept":
                targets = [rest] if rest else [c["account"] for c in work.candidates_view() if c["status"] == "validated"]
                for t in targets:
                    print(f"  {t}: {'accepted' if work.accept(t) else 'cannot be accepted (no validated draft against the current sources)'}")
            elif cmd == "unaccept":
                print("  done" if work.unaccept(rest) else "  no such draft")
            elif cmd == "export":
                _print_export(work.export(out_path=rest))
            elif cmd == "refresh":
                r = work.refresh()
                print("  refreshed: " + (work._effects_line(r.get("candidate_effects")) if r.get("ok") else str(r.get("error"))))
            elif cmd == "deck":
                print(_deck_text(work.read_deck(rest)["data"], False))
            elif cmd == "update":
                path, _, out = rest.partition(" ")
                r = work.update_deck(path, out.strip())
                print(_deck_text(r["data"], True) if r.get("ok") else json.dumps(r.get("error"), ensure_ascii=False))
            elif cmd == "status":
                print(json.dumps(work.status(), ensure_ascii=False, indent=1, default=str))
            elif cmd == "mapping":
                r = T.call_tool(work.source, "explain_mapping", {"account": rest})
                print(json.dumps(r.data if r.ok else r.error, ensure_ascii=False, indent=1, default=str))
            elif cmd == "override":
                account, _, sheet = rest.partition(" ")
                if not account or not sheet.strip():
                    print("  usage: /override ACCOUNT SHEET")
                else:
                    r = work.set_mapping_override(account, sheet.strip())
                    print("  read again with the override: " + (work._effects_line(r.get("candidate_effects")) if r.get("ok") else str(r.get("error"))))
            elif cmd == "clear-override":
                r = work.clear_mapping_override(rest)
                print("  read again without it: " + (work._effects_line(r.get("candidate_effects")) if r.get("ok") else str(r.get("error"))))
            elif cmd == "overrides":
                print(json.dumps(work.mapping_overrides, ensure_ascii=False))
            elif cmd == "components":
                parts = rest.split()
                args_ = {"account": parts[0] if parts else ""}
                if len(parts) > 1:
                    args_["period"] = parts[1]
                if len(parts) > 2:
                    args_["offset"] = int(parts[2])
                r = T.call_tool(work.source, "get_account_components", args_)
                print(json.dumps(r.data if r.ok else r.error, ensure_ascii=False, indent=1, default=str))
            elif cmd == "base-run":
                r = work.set_base_run(rest)
                check = r.get("base_run_check") or {}
                print(f"  base run bound: check {check.get('status')}" + (f" -- {'; '.join(check.get('reasons') or [])[:300]}" if check.get("reasons") else ""))
            elif cmd == "first-deck":
                plan = work.first_generation_plan()
                print("  " + plan["why"])
                for step in plan["steps"]:
                    print(f"  - {step['what']}\n    {step['command']}")
            elif cmd == "books":
                print(json.dumps(work.shared.summary(), ensure_ascii=False, indent=1, default=str))
            elif cmd == "save":
                print("  saved to", work.save(rest or None))
            else:
                print(f"  unknown command /{cmd}; /help")
        except Exception as exc:                                    # noqa: BLE001
            print(f"  ERROR: {type(exc).__name__}: {exc}")
    st = work.status()
    u = st["usage"]
    print(f"\nmodel calls {u['model_calls']}  tokens est. {u['prompt_tokens_est']}+{u['completion_tokens_est']}"
          + (f"  provider reported {u['provider_prompt_tokens']}+{u['provider_completion_tokens']}" if u["provider_reported"] else "  (provider reported none)")
          + f"  {u['seconds']}s")
    print(f"session kept in {work.path}" if work.path else "session not kept (use --session FILE to keep it)")
    return 0


def cmd_ask_session(args) -> int:
    work = _work(args)
    code = _print_turn(work.ask(args.question), args.json)
    if work.path:
        print(f"(session: {work.path})")
    return code


def cmd_report(args) -> int:
    work = _work(args)
    code = _print_turn(work.report(args.request or "", args.account or "", export=args.export, out_path=args.out or ""), args.json)
    if not args.json:
        _print_candidates(work.candidates_view(), work.unresolved())
    return code


def cmd_candidates(args) -> int:
    work = _work(args)
    views = work.candidates_view()
    if args.json:
        print(json.dumps({"candidates": views, "unresolved": work.unresolved(), "status": work.status()}, ensure_ascii=False, indent=2, default=str))
    else:
        _print_candidates(views, work.unresolved())
    return 0


def cmd_accept(args) -> int:
    work = _work(args)
    ok = work.accept(args.account)
    print(f"{args.account}: {'accepted' if ok else 'cannot be accepted (no validated draft against the current sources)'}")
    return 0 if ok else 2


def cmd_export(args) -> int:
    work = _work(args)
    result = work.export(out_path=args.out or "")
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
    else:
        _print_export(result)
    return 0 if result.get("ok") else 2


def cmd_session(args) -> int:
    with open(args.file, encoding="utf-8") as fh:
        data = json.load(fh)
    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
        return 0
    print(f"session {data['id']}  saved {data['saved']}  workbook {data['source']['workbook']}  source version {data['source']['source_version']}")
    print(f"model {data['model']}   turns {len(data['turns'])}   model calls {data['model_calls']}   usage {data['usage']}")
    for t in data["turns"]:
        print(f"  [{t['n']}] {t['mode']:7s} ok={t['ok']!s:5s} stale={t['stale']!s:5s} stop={str(t.get('stop_reason') or '-'):14s} {t['request'][:70]}"
              + (f"  -- {str((t.get('report') or {}).get('error'))[:120]}" if (t.get("report") or {}).get("error") else ""))
    for account, c in data["candidates"].items():
        state = "invalid" if c["invalid_reason"] else ("accepted" if c["accepted"] else "draft")
        print(f"  draft {account}: {state}  from {c['origin']}" + (f"  -- {c['invalid_reason'][:140]}" if c["invalid_reason"] else ""))
    print("(read from the file only; the workbook was not loaded, so whether it has changed since is not checked)")
    return 0


def cmd_book(args) -> int:
    """The whole databook: every account in scope written from its own evidence, the statements' overviews, one deck."""
    from fdd_utils.agent import book as B
    from fdd_utils.agent.flag import agent_policy, parse_role
    model = None
    args.nav_qoe = args.nav_qoe or args.pages_only                  # 2026-12-15: the pages alone are the pages, so the tick and the flag are for this run
    if args.scripted:
        with open(args.scripted, encoding="utf-8") as fh:
            model = ScriptedModel(json.load(fh))
    overrides = dict(x.split("=", 1) for x in (args.mapping_override or []) if "=" in x) or None
    if args.pages_only and model is None:
        if not args.model:
            args.model, args.model_name = PAGES_MODEL if not args.model_name else (PAGES_MODEL[0], args.model_name)
        args.routing = args.routing or "single"                    # one model for the two pages, whatever config.yml says about escalation
    model_type, model_name = (args.model or "", args.model_name) if model is not None else _default_choice(args)
    config = None
    if args.buyside or args.nav_qoe:                # 2026-12-07: the owner tries the adviser's writer on a few accounts without editing config.yml
        import copy
        from fdd_utils.agent import flag as F
        config = copy.deepcopy(F._config(None))
        if args.buyside:
            config.setdefault("agent", {})["buyside"] = True
        if args.nav_qoe:                            # 2026-12-14: the QoE and NAV pages of the deck, as the app's "inc NAV&QoE" box with agent.nav_qoe on
            config.setdefault("agent", {})["nav_qoe"] = True
    def make_work():
        made = B.open_book(args.databook, entity=args.entity or "", sheet=args.sheet, financials_from=args.financials_from,
                           financials_sheet=args.financials_sheet, mapping_overrides=overrides, model_type=model_type,
                           model_name=model_name, model=model,
                           escalation=parse_role(args.escalation_model) if args.escalation_model else None,
                           policy=agent_policy(mode=args.routing), thinking=args.thinking or "", session_path=args.session, config=config)
        if args.nav_qoe:
            made.source.include_bridges = True
        return made
    work = make_work()
    if args.pages_only:
        if (getattr(args, "runs", 1) or 1) > 1 and not (args.deck or args.dry_run or args.ping):
            return _pages_runs(args, work, make_work)
        return _pages_deck(args, work) if args.deck and not (args.dry_run or args.ping) else _pages_only(args, work)
    accounts = work.entity_accounts()
    if args.limit:
        accounts = accounts[:args.limit]
    if args.dry_run or args.ping:
        lines, ok = B.preflight(work, accounts, max_calls=args.max_calls, max_tokens=args.max_tokens, ping=args.ping)
        print("\n".join(lines))
        return 0 if ok else 2
    bar = None
    try:
        from tqdm import tqdm
        bar = tqdm(total=len(accounts), desc="accounts", file=sys.stderr, dynamic_ncols=True)
    except Exception:                                                # noqa: BLE001
        pass

    def on_account(key, turn):
        if bar is not None:
            bar.update(1)
            bar.set_postfix(ok=sum(1 for c in work.source.candidates.values() if c.accepted and c.validated), calls=work.model_calls)

    result = B.run_book(work, accounts, on_account=on_account, deck=not args.no_deck, out_path=args.out or "", max_calls=args.max_calls, max_tokens=args.max_tokens,
                        on_survey=lambda e: bar.set_postfix_str(("survey " + e["text"])[:60]) if bar is not None else None)
    if bar is not None:
        bar.close()
    if args.paragraphs:
        with open(args.paragraphs, "w", encoding="utf-8") as fh:
            fh.write(_paragraphs(work, accounts))
        print(f"paragraphs: {args.paragraphs}")
    return _print_book(result, args)


def _databook_in(folder: str):
    """(path, what to say) for a folder given where a databook is expected: the one workbook in it (looked for under it too), or ("", why not). Opening a folder as a
    file is 'PermissionError: [Errno 13]' on Windows, which says nothing of the kind (2026-12-15, the first real try of --pages-only, with the folder the probe takes)."""
    found = sorted(os.path.join(root, name) for root, _dirs, names in os.walk(folder) for name in names
                   if name.lower().endswith((".xlsx", ".xlsm")) and not name.startswith("~$"))
    if len(found) == 1:
        return found[0], f"databook: {found[0]}  (the one workbook in {folder})"
    if not found:
        return "", f"ERROR: {folder} is a folder and holds no .xlsx or .xlsm workbook"
    return "", f"ERROR: {folder} is a folder with {len(found)} workbooks; name one of them:\n" + "\n".join(f"  {path}" for path in found[:20])


def _pages_deck(args, work) -> int:
    """`book --pages-only --deck`: the first account and the two pages written, the deck saved, and the text of the pages read back from the file. The deck is a
    one-account deck (its delivery says so); what it is for is whether the commentary reaches the page."""
    from fdd_utils.agent import book as B, nav_qoe as NQ
    accounts = work.entity_accounts()[:1]
    NQ.prepare(work)
    print("\n".join(NQ.plan_lines(work)))
    out = args.out or os.path.join(getattr(args, "folder", None) or "", PAGES_PREFIX + "check.pptx")
    result = B.run_book(work, accounts, overview=False, deck=True, out_path=out, max_calls=args.max_calls, max_tokens=args.max_tokens)
    print(RULE)
    if not result.deck_path:
        print("NO DECK: " + "; ".join(result.summary_lines(os.path.basename(args.databook))[-3:]))
        return 2
    lines = [f"this deck holds {len(accounts)} of {len(work.entity_accounts())} accounts on purpose (the pages are what is being tried); the whole book is "
             f"`python fdd_agent.py book {args.databook} --nav-qoe`"]
    readback, pending, pages = _pages_readback(work, result)
    print("\n".join(lines + readback + _original_lines(args, work)))
    return 0 if pages and not pending else 2


def _original_lines(args, work):
    """The pages against the team's report (--original), or nothing when none is named. Free: a file is read."""
    if not getattr(args, "original", None):
        return []
    from fdd_utils.agent import nav_qoe as NQ, pages_compare as PC
    sentences = NQ.commentary_with_schedule(work.source)        # the page's words in full: the writer's sentences and the schedule it lists itself
    return [RULE] + PC.compare_lines(args.original, sentences)


def _pages_readback(work, result):
    """(lines, pages still blank, pages) for a deck a run made with the pages: the slides one by one, the text of the pages as the saved file holds it, what the delivery
    says about them, and the books. Also written, as UTF-8, next to the deck, because a Windows console shows Chinese with stray spaces."""
    from fdd_utils.agent import nav_qoe as NQ
    pages = len(NQ.ensure_bridges(work.source).bridges)
    # a page whose commentary went on to another has more slides than kinds: the export's record says how many were added
    recorded = ((getattr(work.source, "exports", None) or [{}])[-1] or {}).get("bridge_pages") or []
    text, pending = NQ.deck_pages_text(result.deck_path, sum(int(p.get("pages", 1)) for p in recorded) or pages)
    lines = [f"deck: {result.deck_path}", "slides:"] + NQ.deck_outline(result.deck_path) + text
    lines += [f"[{f['severity']}] {f['code']}: {f['message']}" for f in result.delivery.get("findings") or [] if str(f.get("code") or "").startswith("BRIDGE_")]
    books = result.books()
    lines.append(f"{pending} of {pages} page(s) still read 'not generated yet'   model calls {books['calls']}   charged tokens {books['charged_tokens']:,}"
                 + (f"   cost {books['cost']:.2f} yuan" if books.get("cost") is not None else ""))
    text_file = os.path.splitext(result.deck_path)[0] + "_pages.txt"
    with open(text_file, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    lines.append(f"(the same, as UTF-8, in {text_file})")
    return lines, pending, pages


#: what a run of the pages leaves in the databook's folder: the deck of `--deck` and the whole printed result (a person, or a reviewer reading by path, opens it there).
#: The prefix keeps the folder's own report apart from them: the report is the one .pptx in the folder that does not start with it.
PAGES_PREFIX = "fdd_pages_"


def _made_by_this_tool(path: str) -> bool:
    """A deck this tool wrote: a name from PAGES_PREFIX, a time stamp in the name (the app and `book` write <entity>_<YYYYMMDD>_<HHMMSS>), the delivery label of a blocked
    or reviewed deck (_DRAFT-BLOCKED, _REVIEW), or the sidecar `.delivery.json` beside it. Found 2026-12-15: the folder held a deck the app had made, and the report was
    not the folder's one .pptx."""
    import re
    name = os.path.basename(path)
    stem = os.path.splitext(name)[0]
    return (name.startswith(PAGES_PREFIX) or bool(re.search(r"_\d{8}_\d{6}", stem)) or stem.endswith(("_DRAFT-BLOCKED", "_REVIEW"))
            or os.path.exists(path + ".delivery.json"))


def _original_in(folder: str):
    """(path, what to say) for the team's report in the databook's folder: its one .pptx (looked for under it too) that this tool did not write. ("", why not) when there
    is none, or several, in which case --original names one."""
    found = sorted(os.path.join(root, name) for root, _dirs, names in os.walk(folder) for name in names
                   if name.lower().endswith(".pptx") and not name.startswith("~$") and not _made_by_this_tool(os.path.join(root, name)))
    if len(found) == 1:
        return found[0], f"original report: {found[0]}  (the one .pptx in {folder})"
    if not found:
        return "", f"no .pptx in {folder}, so the pages are not held against a report (put the report there, or name it with --original)"
    return "", f"{len(found)} .pptx files in {folder}; name the report with --original:\n" + "\n".join(f"  {path}" for path in found[:20])


class _Tee:
    """stdout that also goes to a file as UTF-8 (a Windows console shows Chinese with stray spaces; the file does not, and a reviewer can read it by path)."""

    def __init__(self, stream, path):
        self.stream, self.file = stream, open(path, "w", encoding="utf-8")

    def write(self, text):
        if not self.file.closed:                        # colorama, at exit, writes a reset to the stream it wrapped: ours, by then closed (seen 2026-12-15, Windows)
            self.file.write(text)
        return self.stream.write(text)

    def flush(self):
        if not self.file.closed:
            self.file.flush()
        self.stream.flush()

    def __getattr__(self, name):
        return getattr(self.stream, name)

    def close(self):
        self.file.close()


def _pages_only(args, work) -> int:
    """`book --pages-only`: the QoE and NAV pages' commentary on their own. Prints what there is to write, then (unless --dry-run/--ping) what each page came to."""
    from fdd_utils.agent import book as B, nav_qoe as NQ
    keys = NQ.prepare(work)
    print("\n".join(NQ.plan_lines(work)))
    if args.dry_run or args.ping:
        lines, ok = B.preflight(work, keys, max_calls=args.max_calls, max_tokens=args.max_tokens, ping=args.ping)
        print("\n".join(lines))
        if getattr(args, "original", None):
            from fdd_utils.agent import pages_compare as PC
            print(RULE)
            print("\n".join(PC.original_lines(args.original)))
        return 0 if ok and keys else 2
    if not keys:
        print("nothing to write: no QoE or NAV table can be written about (see above)")
        return 2
    bar = None
    try:
        from tqdm import tqdm
        bar = tqdm(total=len(keys), desc="pages", file=sys.stderr, dynamic_ncols=True)
    except Exception:                                                # noqa: BLE001
        pass
    B.run_pages(work, on_account=(lambda key, turn: bar.update(1)) if bar is not None else None, max_calls=args.max_calls, max_tokens=args.max_tokens)
    if bar is not None:
        bar.close()
    print(RULE)
    print("\n".join(NQ.report_lines(work)))
    print("\n".join(_original_lines(args, work)))
    books = work.shared.summary()
    print(f"model calls {books['calls']}   charged tokens {books['charged_tokens']:,}" + (f"   cost {books['cost']:.2f} yuan" if books.get("cost") is not None else ""))
    sentences, _ = NQ.commentary_from(work.source)
    return 0 if all(sentences.get(kind) for kind in NQ.KINDS if kind in NQ.ensure_bridges(work.source).bridges) else 2


def _pages_runs(args, first, make_work) -> int:
    """`pages DATABOOK --runs N`: the two pages written N times, each in a session of its own, and what changes from one run to the next. What the model writes differs
    from run to run (2026-12-15: the same book gave 12, 12 and 10 of the report's 12 reachable figures on three runs of one version), so one run says little about a
    change to the brief; N runs say how often each figure is quoted. Each run prints as a single run does, without the report; the report is held against every run once,
    at the end. Costs N times a single run."""
    from fdd_utils.agent import book as B, nav_qoe as NQ, pages_compare as PC
    original = getattr(args, "original", None)
    bar = None
    try:
        from tqdm import tqdm
        bar = tqdm(total=args.runs, desc="runs", file=sys.stderr, dynamic_ncols=True)
    except Exception:                                                # noqa: BLE001
        pass
    runs, hits, ok = [], {}, True
    for n in range(1, args.runs + 1):
        work = first if n == 1 else make_work()
        keys = NQ.prepare(work)
        if not keys:
            print("nothing to write: no QoE or NAV table can be written about (see the plan lines of a single run)")
            return 2
        B.run_pages(work, max_calls=args.max_calls, max_tokens=args.max_tokens)
        if bar is not None:
            bar.update(1)
        sentences, _findings = NQ.commentary_from(work.source)
        page_words = NQ.commentary_with_schedule(work.source)
        books = work.shared.summary()
        left = [line for line in NQ.left_out_lines(work.source) if " not on the page: " in line]
        found = [(kind, raw, quoted) for kind, raw, quoted in (PC.figure_hits(original, page_words) if original and os.path.isfile(original) else [])]
        for kind, raw, quoted in found:
            hits.setdefault((kind, raw), [0, 0])
            hits[(kind, raw)][0] += 1 if quoted else 0
            hits[(kind, raw)][1] += 1
        runs.append({"qoe": len(sentences.get("QoE") or []), "nav": len(sentences.get("NAV") or []), "left": len(left), "quoted": sum(1 for f in found if f[2]), "of": len(found),
                     "calls": books["calls"], "tokens": books["charged_tokens"], "cost": books.get("cost") or 0.0})
        ok = ok and all(sentences.get(kind) for kind in NQ.KINDS if kind in NQ.ensure_bridges(work.source).bridges)
        print(RULE)
        r = runs[-1]
        print(f"run {n} of {args.runs}: QoE {r['qoe']} and NAV {r['nav']} sentence(s) on the pages, {r['left']} left out"
              + (f", the report's figures quoted {r['quoted']} of {r['of']}" if r["of"] else "") + f"; {r['calls']} calls, {r['tokens']:,} tokens, {r['cost']:.2f} yuan")
        print("\n".join(NQ.report_lines(work)))
    if bar is not None:
        bar.close()
    print(RULE)
    span = lambda key: f"{min(r[key] for r in runs)} to {max(r[key] for r in runs)}"                       # noqa: E731
    print(f"{args.runs} runs: QoE {span('qoe')} sentence(s), NAV {span('nav')}; left out {sum(r['left'] for r in runs)} in all; "
          f"{sum(r['calls'] for r in runs)} calls, {sum(r['tokens'] for r in runs):,} tokens, {sum(r['cost'] for r in runs):.2f} yuan")
    if hits:
        print("the report's figures by the runs that quote them (a figure the databook does not hold is quoted by none):")
        for count in sorted({c[0] for c in hits.values()}, reverse=True):
            names = [f"{raw} ({kind})" for (kind, raw), c in hits.items() if c[0] == count]
            print(f"  {count} of {args.runs}: " + ", ".join(names))
    return 0 if ok else 2


def _paragraphs(work, accounts) -> str:
    """Each account's paragraph as the deck would print it, with how its sentences were judged: what a person reads to judge the writing."""
    out = []
    for key in accounts:
        c = work.source.candidates.get(key)
        if c is None:
            out.append(f"== {key}: no paragraph\n")
            continue
        verdicts: Dict[str, int] = {}
        for v in (c.outcome or {}).get("verdicts") or []:
            verdicts[v.get("verdict")] = verdicts.get(v.get("verdict"), 0) + 1
        out.append(f"== {key} ({', '.join(f'{k} {n}' for k, n in verdicts.items()) or 'not judged'})\n" + "".join(str(x.get("text") or "") for x in c.claims or []) + "\n")
    return "\n".join(out)


def _print_book(result, args) -> int:
    if getattr(args, "json", False):
        print(json.dumps({"accounts": result.accounts, "finished": result.finished, "marked": result.marked, "deck": result.deck_path,
                          "delivery": result.delivery.get("status"), "stopped": result.stopped, "books": result.books()},
                         ensure_ascii=False, indent=2, default=str))
    else:
        print(RULE)
        print("\n".join(result.summary_lines(os.path.basename(args.databook))))
        if getattr(args, "nav_qoe", False) and result.deck_path:        # the pages' text and the slides, read back from the saved deck (nothing to fill in)
            print(RULE)
            print("\n".join(_pages_readback(result.work, result)[0] + _original_lines(args, result.work)))
    ready = bool(result.deck_path) and result.delivery.get("status") == "ready"
    return 0 if ready else 2


def cmd_summary(args) -> int:
    from fdd_utils.agent.tools import call_tool
    session = _session(args)
    result = call_tool(session, "numerical_summary")
    if args.json:
        print(json.dumps(result.to_dict(), ensure_ascii=False, indent=2, default=str))
    else:
        print(f"{os.path.basename(args.databook)}  source version {session.source_version}  statements: {session.binding.statement_source or '?'}")
        for line in (result.data.get("lines") or []):
            print(line)
        trace = result.data.get("traceability") or {}
        print(f"\ntraceability: {trace.get('traced')} of {trace.get('numbers_printed')} printed numbers resolve to a fact"
              + ("" if result.ok else f"  -- {result.error}"))
    return 0 if result.ok else 2


def cmd_describe(args) -> int:
    """Where an account's figures come from and how its rows are grouped; --propose C,B shows the labels a reading would give. Free."""
    from fdd_utils.agent import layout as LY
    session = _session(args)
    if not args.account:
        print("accounts: " + ", ".join(session.contracts))
        print("name one with --account")
        return 0
    if args.propose:
        item, _, cat = args.propose.partition(",")
        data = LY.propose_layout(session, args.account, item.strip(), cat.strip())
    else:
        data = LY.describe_account(session, args.account, rows=args.rows, shape=args.shape)
    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2, default=str))
        return 0
    if args.propose:
        print(f"{data['account']}: item column {data['layout']['item_col']}, category column {data['layout'].get('category_col') or '-'}: "
              f"{data['rows_relabelled']} of {data['rows_in_account']} rows get a new label, {data['headings']} heading(s) in the deck, "
              f"labels that repeat {data['repeated_before']} -> {data['repeated_after']}; the figures do not change")
        for x in data["preview"]:
            print(f"  row {x['excel_row']:>4}  {x['was']!s:<28} -> {x['becomes']}")
        return 0
    print(f"{data['account']}  sheet {data['sheet']!r}  {data['rows_read']} rows read  reading in force: {data['layout_in_force'] or 'none'}")
    tie = data["tie"]
    print("rows vs the tab's total: " + (f"differ by {tie['difference']:,}" if tie.get("checked") and not tie.get("ties") else "add up" if tie.get("checked") else "no total row"))
    for c in data["columns"]:
        if c["text_rows"] or c["number_rows"]:
            print(f"  col {c['col']:<3} {c['role'] or '':<30} text rows {c['text_rows']:>4}  figure rows {c['number_rows']:>4}  different texts {c['distinct_text']:>4}"
                  + ("" if args.shape else f"  header {c['header']!r}  e.g. {c.get('examples')}"))
    for r in data["repeated_labels"]:
        print(f"  label {r['label']!r} stands on {r['times']} rows: {r['excel_rows']}")
    rv = data.get("report_view")
    if rv:
        print(f"the table the deck draws is a block of the tab: header row {rv['header_row']}, label column {rv['label_col']}, {rv['rows_in_deck']} rows in the deck, "
              f"{rv['headings_in_the_source']} heading row(s) in the source, last row read {rv['last_row_read']}, ties: {rv['ties']}"
              + ("" if args.shape else f"  title {rv['title']!r}"))
        for run in rv["runs"]:
            where = f"row {run['rows'][0]}" if run["rows"][0] == run["rows"][1] else f"rows {run['rows'][0]}-{run['rows'][1]}"
            print(f"    {where:<14} {run['pattern']:<14} " + (f"HEADING {run.get('text')!r}" if run.get("heading") else f"x{run['n']}"))
    else:
        print("the deck draws no ready-made block of the tab for this account (see 'rows read' above)")
    print(f"suggestion: {data['suggestion'] or 'none'}")
    return 0


def _survey_lines(survey, name: str, asked: bool) -> List[str]:
    """What a survey found, as `survey` prints it: a line a Financials line, its gaps and hits, the agent's notes, the ranges it bound, what it asks
    and which headlines it confirmed. `findings --survey` prints it too, so one paid run shows both steps (2026-12-05)."""
    from fdd_utils.agent import graph as G
    out: List[str] = []
    shown = [x for x in survey.lines if x.status != G.SKIPPED]
    out.append(f"{name}  {len(shown)} Financials lines to report on, {len(survey.unmatched())} with no tab, {survey.steps} steps"
               + (f", {survey.model_calls} model call(s)" if asked else "")
               + (f"  STOPPED: {survey.stopped}" if survey.stopped else "") + (f"  MODEL PART ENDED EARLY: {survey.error}" if survey.error else ""))
    for x in shown:
        value = "" if x.value is None else f"{x.value / 10000:,.1f}万"
        detail = (f"{len(x.hits)} hit(s) outside the Financials" if not x.tab else
                  f"{x.support.get('detail_lines', 0)} schedule / {x.support.get('supporting_lines', 0)} supporting / {x.support.get('notes', 0)} notes")
        out.append(f"  {x.statement}  {x.name[:34]:<34} {value:>12}  {x.tab or '(no tab)':<26} {x.status:<10} {detail}")
    for x in shown:
        for gap in x.gaps:
            out.append(f"  gap  {x.name}: {gap}")
        for hit in x.hits[:3]:
            out.append(f"  hit  {x.name}: {hit['location']} {str(hit.get('text') or '')[:70]!r}")
    for x in shown:
        for note in getattr(x, "insight", []) or []:
            out.append(f"  note {x.name}: {note[:160]}")
    for b in getattr(survey, "bindings", {}).values():
        if b.located_by != "python":
            out.append(f"  bind {b.id} {b.line}: {b.role} {b.sheet}!{b.range} {b.stage or 'no stage'} [{b.status}] {b.tie_summary()} {len(b.facts)} fact(s)"
                       + (f" - {b.note}" if b.note else "") + (f" ({b.why[:60]})" if b.why else ""))
    for x in shown:
        for q in getattr(x, "questions", []) or []:
            out.append(f"  ask  {x.name}: {q[:160]}")
        if getattr(x, "confirmed", ""):
            out.append(f"  headline of {x.name} confirmed by {x.confirmed}")
    return out


def _survey_did(survey) -> List[str]:
    """What the model did in the survey, counted: its replies (and those cut off or not read), its steps by kind, what came back refused or
    ignored. 2026-12-06: the first real run printed 32 replies and 140 steps and nothing bound, confirmed or asked, and nothing said why."""
    from collections import Counter
    from fdd_utils.agent import graph as G
    # the model's own steps: Python's reading is left out, and so is the record a bind or a confirm also writes on its own (phase "bind")
    mine = [t for t in survey.trail if t.get("node") not in (G.NODE_INVENTORY, G.NODE_LOCATE, G.NODE_SUPPORT) and t.get("phase") != "bind"]
    problems = Counter(t.get("did") for t in mine if t.get("node") == "model")
    kinds = Counter(t.get("node") for t in mine if t.get("node") != "model")
    bad = Counter(f"{t.get('node')}: {' '.join(str(t.get('gate') or '').split())[:70]}" for t in mine
                  if t.get("node") != "model" and any(w in str(t.get("gate") or "").lower() for w in ("refused", "ignored", "sent back", "no such", "not ", "already", "stopped")))
    out = [f"survey did: {survey.model_calls} reply(ies)" + ("".join(f", {n} {k}" for k, n in problems.items()) if problems else "")
           + "; steps " + (", ".join(f"{k} {n}" for k, n in kinds.most_common()) or "none")]
    out += [f"  refused/ignored x{n}  {k}" for k, n in bad.most_common(10)]
    for t in [t for t in mine if t.get("node") == "model"][:3]:
        out.append(f"  reply problem: {str(t.get('gate') or '')[:400]}")
    return out


def _survey_trail(survey) -> List[str]:
    from fdd_utils.agent import graph as G
    return [f"step {t.get('step', ''):>3} {t.get('node', ''):<9} {str(t.get('line') or '')[:30]:<30} {str(t.get('did') or '')[:80]}  -> {str(t.get('gate') or '')[:400]}"
            for t in survey.trail if t.get("node") not in (G.NODE_INVENTORY, G.NODE_LOCATE, G.NODE_SUPPORT)]


def cmd_survey(args) -> int:
    """The Financials line by line: which tab holds it, what the workbook holds under it, and for a line with no tab, where else the workbook
    speaks of it. No model is asked and nothing is written. Free."""
    from tqdm import tqdm
    from fdd_utils.agent import flag as F
    from fdd_utils.agent import graph as G
    if args.ask:                                    # a model supervises: a few calls, paid
        work = _work(args)
        session, steps = work.source, int(args.steps or F.survey_steps(work.config))
        bar = tqdm(total=steps, desc="supervisor replies", leave=False)
        router = work._router()
        if args.explore:                            # --explore on a config with agent.explore off: the replies get the explore ceiling too
            router.purpose_output = F.explore_outputs(work.config)
        survey = G.supervise(session, router, role=F.survey_role(work.config), max_steps=steps, explore=bool(args.explore or F.explore(work.config)),
                             progress=lambda done, ceiling, name: (bar.update(1), bar.set_postfix_str(str(name)[:24])))
        bar.close()
    else:
        session = _session(args)
        bar = tqdm(total=3 * max(1, len(session.reconciliation[0]) + len(session.reconciliation[1])) if session.reconciliation else 1, desc="lines", leave=False)
        survey = G.run_survey(session, progress=lambda done, ceiling, name: (bar.update(1), bar.set_postfix_str(name[:24])))
        bar.close()
    if args.json:
        print(json.dumps(survey.to_dict(), ensure_ascii=False, indent=2, default=str))
        return 0
    print("\n".join(_survey_lines(survey, os.path.basename(args.databook), asked=bool(args.ask))))
    if args.ask:
        print(f"  usage: {work._router().budget.charged_tokens:,} tokens charged over {work._router().budget.calls} call(s)"
              + (f", cost {work._router().budget.cost}" if work._router().budget.cost is not None else ""))
    if args.trail:
        for t in survey.trail:
            print(f"  step {t['step']:>3} {t['node']:<9} {t['line'][:30]:<30} {t['did'][:60]}  -> {t['gate']}" + (f"   saw: {str(t['seen'])[:160]}" if t.get("seen") else ""))
    return 0


def cmd_findings(args) -> int:
    """Step 4 on its own: the agent starts from the Financials and works through the areas a buyer's adviser covers (a model, paid). Prints a short summary
    to paste back and writes the whole run (the panel, every step, every finding with its figures checked) to findings_run.json and findings_run.txt."""
    from tqdm import tqdm
    from fdd_utils.agent import findings as FD
    from fdd_utils.agent import flag as F
    from fdd_utils.agent import graph as G
    work = _work(args)
    source = work.source
    router = work._router()
    steps = int(args.steps or F.findings_steps(work.config))
    survey = None
    explore = bool(args.explore or F.explore(work.config))
    if explore:                                     # the survey's and the findings' replies may write past the role's max_output (agent.explore_max_output)
        router.purpose_output = F.explore_outputs(work.config)
    if args.survey:                                 # the survey with a model first, as the app does when agent.survey is on
        bar = tqdm(total=int(F.survey_steps(work.config)), desc="survey replies", leave=False)
        survey = G.supervise(source, router, role=F.survey_role(work.config), max_steps=int(F.survey_steps(work.config)), explore=explore,
                             progress=lambda done, ceiling, name: (bar.update(1), bar.set_postfix_str(str(name)[:24])))
        bar.close()
    elif explore:
        from fdd_utils.agent import state as S
        survey = S.attach(source)                   # Python's reading and its bindings: the state step 4 works on
    else:
        survey = G.run_survey(source)
    bar = tqdm(total=steps, desc="findings replies", leave=False)
    state = {"done": 0}

    def tick(done: int, ceiling: int) -> None:
        bar.update(done - state["done"])
        state["done"] = done

    result = FD.investigate(source, router, role=F.findings_role(work.config), survey=survey, max_steps=steps, state=survey, explore=explore,
                            on_step=lambda s: bar.set_postfix_str(f"{s['kind']}: {s['text']}"[:40]), progress=tick)
    bar.close()
    budget = router.budget
    result["usage"] = {"calls": budget.calls, "charged_tokens": budget.charged_tokens, "cost": budget.cost}
    with open("findings_run.json", "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2, default=str)
    kinds: Dict[str, int] = {}
    for s in result["steps"]:
        kinds[s["kind"]] = kinds.get(s["kind"], 0) + 1
    lines = [f"findings: {len(result['findings'])}  replies: {result['model_calls']} of {steps}  steps by kind: " + ", ".join(f"{k} {v}" for k, v in sorted(kinds.items()))
             + f"  usage: {budget.charged_tokens:,} tokens, {budget.calls} call(s)" + (f", cost {budget.cost}" if budget.cost is not None else "")
             + (f"  STOPPED: {result['error']}" if result["error"] else "")]
    lines.append("areas: " + "; ".join(f"{k} {a['state']}" for k, a in result["areas"].items()))
    for k, a in result["areas"].items():
        if a["state"] in ("cleared", "no_data") and a["why"]:
            lines.append(f"  {k} {a['state']}: {a['why'][:120]}")
    for i, f in enumerate(result["findings"], 1):
        bad = sum(1 for c in f.get("checks") or [] if c.get("status") not in ("ok", "mixed", "sign"))
        mixed = sum(1 for c in f.get("checks") or [] if c.get("status") == "mixed")
        signs = sum(1 for c in f.get("checks") or [] if c.get("status") == "sign")
        lines.append(f"  {i}. [{f['severity']}] {f['title']}  areas {','.join(f.get('areas') or []) or '-'}  accounts {','.join(f.get('accounts') or []) or '-'}  "
                     f"figures {len(f.get('figures') or [])}" + (f" ({bad} not recomputed)" if bad else "") + (f" ({mixed} mixing a part-year with a full year)" if mixed else "")
                     + (f" ({signs} giving a number the other sign)" if signs else "") + (f" (words: {len(f['wording'])} flagged)" if f.get("wording") else "")
                     + (f"  bindings {','.join(f['bindings'])}" if f.get("bindings") else ""))
    opened = [s["text"] for s in result["steps"] if s["kind"] == "open"]
    lines.append("opened: " + (", ".join(t.replace("Opened ", "").split(":")[0] for t in opened) or "none"))
    lines.append("searched: " + (", ".join(s["text"].replace("Searched ", "") for s in result["steps"] if s["kind"] == "search")[:400] or "none"))
    if args.survey:                                 # one paid run shows both steps: what the survey bound and confirmed, then the findings
        lines = (["SURVEY (step 2)"] + _survey_lines(survey, os.path.basename(args.databook), asked=True) + _survey_did(survey)
                 + ["", "FINDINGS (step 4; usage counts the survey too)"] + lines)
    lines += [f"  reply problem: {s['text'][:400]}" for s in result["steps"] if s["kind"] in ("cut", "unreadable")][:3]
    lines += [f"  not taken: {s['text'][:200]}" for s in result["steps"] if s["kind"] == "ignored"][:4]
    summary = "\n".join(lines)
    with open("findings_run.txt", "w", encoding="utf-8") as fh:
        raw = [t.get("raw") for t in (survey.trail if survey is not None else []) if t.get("node") == "model" and t.get("raw")] + list(result.get("problem_replies") or [])
        fh.write(summary + ("\n\nSURVEY TRAIL\n" + "\n".join(_survey_trail(survey)) if args.survey else "")
                 + ("\n\nREPLIES CUT OR NOT READ (whole)\n" + "\n\n----\n".join(raw) if raw else "")
                 # 2026-12-06, the sixth run: no finding, and what the model had sent in its last replies was not kept anywhere
                 + ("\n\nFINDINGS REPLIES WITH A STEP NOT TAKEN (whole, the first three)\n" + "\n\n----\n".join(result["not_taken_replies"][:3])
                    if result.get("not_taken_replies") else "") + "\n\nFINDINGS WITH THEIR FIGURES\n" + _finding_figures(result["findings"]) + "\n\nPANEL\n" + (result.get("panel") or "") + "\n\nSTEPS\n" + "\n".join(f"{s['kind']}: {s['text']}" for s in result["steps"]) + "\n")
    print(summary)
    print("whole run: findings_run.txt and findings_run.json (paste the summary above; send the .txt when asked)")
    return 0 if not result["error"] else 2


def _finding_figures(findings) -> str:
    """Each finding with what it says and every figure as the model wrote it (label = expression = value) and what Python made of it. 2026-12-06:
    a finding said a gross margin of -5.33% on a revenue of 327.3 and a cost of 336.8 (about -2.9%), and only findings_run.json held the expression."""
    out = []
    for i, f in enumerate(findings, 1):
        out.append(f"{i}. [{f.get('severity')}] {f.get('title')}  areas {','.join(f.get('areas') or []) or '-'}  accounts {','.join(f.get('accounts') or []) or '-'}")
        out += [f"   {k}: {' '.join(str(f.get(k)).split())[:400]}" for k in ("what", "why", "ask") if f.get(k)]
        for x, c in zip(f.get("figures") or [], (f.get("checks") or []) + [{}] * len(f.get("figures") or [])):
            out.append(f"   figure {x.get('label')} = {x.get('expr')} = {x.get('value')} {x.get('unit') or ''}  [{c.get('status', '-')}"
                       + (f", Python got {c.get('got')}" if c.get("got") is not None else "") + (f", not seen: {c.get('foreign')}" if c.get("foreign") else "")
                       + (f": {c.get('why')}" if c.get("why") else "") + "]")
        out += [f"   words: {w}" for w in f.get("wording") or []]
    return "\n".join(out) or "(none)"


def cmd_state(args) -> int:
    """Python's first reading as the state every step shares (agent/state.py): the Financials lines, where each is read (the headline binding) and
    what supports it, and the map of the workbook. Free; no model."""
    from fdd_utils.agent import state as S
    session = _session(args)
    book = S.build(session)
    if args.json:
        print(json.dumps(book.to_dict(), ensure_ascii=False, indent=2, default=str))
        return 0
    shown = [x for x in book.lines if x.status != S.SKIPPED]
    print(f"{os.path.basename(args.databook)}  source {book.source_version}  {len(shown)} Financials lines, {len(book.unmatched())} with no tab, "
          f"{len(book.bindings)} binding(s), {len(book.map)} visible sheet(s)")
    for x in shown:
        value = "" if x.value is None else f"{x.value / 10000:,.1f}万"
        head = book.headline_of(x)
        where = f"{head.sheet}!{head.range} {head.stage or 'no stage'}" if head else "(no headline binding)"
        print(f"  {x.statement}  {x.name[:30]:<30} {value:>12}  {x.tab or '(no tab)':<22} {x.status:<9} {where}  supports {len(x.supports)}")
    for row in book.map:
        print(f"  sheet  {row['sheet'][:28]:<28} {row['kind'] or '-':<20} {row['status']:<10} blocks {row['blocks']:>2}  numbers {row['numbers']:>5}"
              + (f"  read for {', '.join(row['accounts'])[:60]}" if row["accounts"] else ""))
    return 0


def cmd_ask(args) -> int:
    if getattr(args, "session", None):
        return cmd_ask_session(args)
    from fdd_utils.agent.controller import AgentController
    from fdd_utils.agent.flag import agent_budget
    session = _session(args)
    controller = AgentController(session, _model(args, session), budget=agent_budget(), language=session.language)
    return _print_run(controller.run(args.question, mode="ask"), args.json)


def cmd_edit_session(args) -> int:
    work = _work(args)
    code = _print_turn(work.edit(args.instruction, args.account or "", accept=args.export, export=args.export, out_path=args.out or ""), args.json)
    if not args.json:
        _print_candidates(work.candidates_view(), work.unresolved())
    return code


def cmd_edit(args) -> int:
    if getattr(args, "session", None):
        return cmd_edit_session(args)
    from fdd_utils.agent.controller import AgentController
    from fdd_utils.agent.flag import agent_budget
    if not args.base_run:
        print("edit needs --base-run: the earlier run whose commentary the other accounts keep.")
        return 1
    if not args.account:
        print("edit needs --account KEY (or --session FILE, which takes the account of the last answer).")
        return 1
    session = _session(args)
    controller = AgentController(session, _model(args, session), budget=agent_budget(), language=session.language)
    return _print_run(controller.run(args.instruction, mode="edit", account=args.account, export=args.export), args.json)


def cmd_diff(args) -> int:
    from fdd_utils.agent.tools import call_tool
    session = _session(args)
    result = call_tool(session, "diff_sources", {"baseline_deck": args.baseline_deck})
    if args.json or not result.ok:
        print(json.dumps(result.to_dict(), ensure_ascii=False, indent=2, default=str))
        return 0 if result.ok else 2
    data = result.data
    print(f"diff mode: {data['mode']}   changed accounts: {data['changed_accounts'] or 'none'}")
    for account, d in (data.get("accounts") or {}).items():
        print(f"  {account}: {d['status']}")
        for c in d.get("changed", [])[:6]:
            print(f"      {c['id']}: {c['old']:,.2f} -> {c['new']:,.2f}")
    if data.get("note"):
        print(data["note"])
    return 0


def cmd_deck(args) -> int:
    from fdd_utils.agent.tools import call_tool
    session = _session(args)
    if args.update:
        result = call_tool(session, "update_deck", {"path": args.deck, "out_path": args.out or ""})
    else:
        result = call_tool(session, "read_deck", {"path": args.deck})
    print(json.dumps(result.to_dict(), ensure_ascii=False, indent=2, default=str) if args.json or not result.ok else _deck_text(result.data, args.update))
    return 0 if result.ok else 2


def _deck_text(data, updated: bool) -> str:
    if updated:
        lines = [f"updated copy: {data['out_path']}   {'COMPLETE' if data.get('complete') else 'PARTIAL'}   applied {len(data['applied'])}, "
                 f"left for a person {data['waiting_for_a_person']}   (the returned deck itself was not written)"]
        lines += [f"  unfinished {u.get('element') or u.get('account')}: {u.get('action')} {u.get('reason') or ''}" for u in data.get("unfinished") or []]
        lines += [f"  next: {step}" for step in data.get("next_steps") or []]
        return "\n".join(lines)
    lines = [f"mode: {data['mode']}   history: {data['history']}   source moved: {data.get('source_moved')}", data.get("note") or ""]
    for action in data.get("actions") or []:
        lines.append(f"  {action.get('element', '')}: {action['action']}  {action.get('reason') or ''}")
    if data.get("summary"):
        lines.append("summary: " + json.dumps(data["summary"], ensure_ascii=False))
    return "\n".join(x for x in lines if x)


def cmd_strip(args) -> int:
    from fdd_utils.pptx.lineage import strip_manifest
    out = strip_manifest(args.deck, args.out)
    print("written:", out)
    return 0


def _utf8_out() -> None:
    """Chinese names to a file: on Windows a redirected stdout is the locale's code page (cp1252), and the first Chinese name raised
    UnicodeEncodeError (2026-12-06, binding_probe ... > probe_lines.txt). A console is UTF-8 already; this only changes a file or a pipe."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def main(argv=None) -> int:
    _utf8_out()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p, databook=True):
        if databook:
            p.add_argument("databook")
        p.add_argument("--entity", default=None)
        p.add_argument("--sheet", default=None, help="Financials sheet (default: auto-detect)")
        p.add_argument("--financials-from", default=None)
        p.add_argument("--financials-sheet", default=None)
        p.add_argument("--json", action="store_true")

    def model_args(p):
        p.add_argument("--model", default=None, help="local | workbench | dashscope | deepseek | openai (default: the model the app starts on, config.yml default.model)")
        p.add_argument("--model-name", default=None)
        p.add_argument("--scripted", default=None, metavar="FILE", help="replay these replies instead of calling a model")
        p.add_argument("--max-model-calls", type=int, default=None, help="a hard cap on model calls over the whole session")
        p.add_argument("--routing", choices=("single", "escalate"), default=None,
                       help="single: one model answers (default; agent.routing). escalate: a second model takes over after repeated failures it could repair")
        p.add_argument("--escalation-model", default=None, metavar="PROVIDER::MODEL",
                       help="the second model (default: agent.models.escalation in config.yml); used only with --routing escalate")
        p.add_argument("--thinking", default=None, metavar="off|on|low|medium|high",
                       help="thinking for the first model; recorded as 'not sent' on provider branches that send no such parameter")

    def session_arg(p, required=False):
        p.add_argument("--session", default=None, required=required, metavar="FILE",
                       help="keep the thread in this file (figures and commentary: a path git does not track)")
        p.add_argument("--base-run", default=None)
        p.add_argument("--mapping-override", action="append", default=None, metavar="ACCOUNT=SHEET",
                       help="read ACCOUNT from SHEET (yours to set; repeatable; kept in the session file)")

    b = sub.add_parser("book"); common(b)
    b.add_argument("--model", default=None, help="local | workbench | dashscope | deepseek | openai (default: the model the app starts on, config.yml default.model; agent.models.primary wins when set)")
    b.add_argument("--model-name", default=None, help="the model within the provider, e.g. the id of Flash in the dropdown")
    b.add_argument("--scripted", default=None, metavar="FILE", help="replay these replies instead of calling a model")
    b.add_argument("--routing", choices=("single", "escalate"), default=None)
    b.add_argument("--escalation-model", default=None, metavar="PROVIDER::MODEL")
    b.add_argument("--thinking", default=None, metavar="off|on|low|medium|high")
    b.add_argument("--limit", type=int, default=None, help="only the first N accounts in scope")
    b.add_argument("--max-calls", type=int, default=None, help="a ceiling on model calls over the whole book (default: agent.max_calls_per_account x accounts)")
    b.add_argument("--max-tokens", type=int, default=None, help="a ceiling on charged tokens over the whole book (default: agent.max_tokens_per_account x accounts)")
    b.add_argument("--no-deck", action="store_true", help="write the paragraphs and stop: no overview, no deck")
    b.add_argument("--dry-run", action="store_true", help="say which model would write, the ceilings and what they allow at its price, then stop: no model call")
    b.add_argument("--ping", action="store_true", help="like --dry-run, plus one tiny call to the model (a few tokens) to see that the key and gateway answer; writes nothing")
    b.add_argument("--out", default=None, metavar="DECK")
    b.add_argument("--pages-only", action="store_true", help="write only the QoE and NAV pages' commentary (two accounts, so a few minutes and the tokens of two): no statement account, no deck; "
                   "prints the sentences that passed and, for a page with none, why. Implies --nav-qoe. With --dry-run or --ping: free")
    b.add_argument("--deck", action="store_true", help="with --pages-only: also write the first account and make the deck (to --out, default fdd_pages_check.pptx in the databook's folder), then print the text "
                   "of the two pages as they stand in the saved deck, and say if one still reads 'not generated yet'")
    b.add_argument("--original", default=None, metavar="REPORT.pptx", help="with --pages-only or --nav-qoe: hold the two pages against the team's own report (a .pptx): the figures its QoE and NAV "
                   "pages quote that ours do not, and the other way round; with --dry-run it only prints what is read of the report. Not needed when DATABOOK is a folder "
                   "with one .pptx in it: that is the report. Free apart from the run itself")
    b.add_argument("--runs", type=int, default=1, metavar="N", help="with --pages-only (and no --deck): write the two pages N times, each in a session of its own, and say how often each "
                   "figure of the report (--original) is quoted. What the model writes differs from run to run, so this is the way to judge a change; it costs N times a single run")
    b.add_argument("--nav-qoe", action="store_true", help="also add the QoE and NAV tables of the databook as two pages at the end of the deck (agent.nav_qoe and the app's \"inc NAV&QoE\" box, for this run)")
    b.add_argument("--buyside", action="store_true", help="the writer as the buyer's adviser for this run (agent.buyside), whatever config.yml says")
    b.add_argument("--paragraphs", default=None, metavar="FILE", help="also write each account's paragraph, with how its sentences were judged, to FILE")
    b.add_argument("--mapping-override", action="append", default=None, metavar="ACCOUNT=SHEET", help="read ACCOUNT from SHEET (yours to set; repeatable)")
    b.add_argument("--session", default=None, metavar="FILE", help="keep the session in this file (figures and commentary: a path git does not track), "
                                                                   "to ask, edit and export from it afterwards")
    b.set_defaults(fn=cmd_book)
    s = sub.add_parser("summary"); common(s); s.set_defaults(fn=cmd_summary)
    ds = sub.add_parser("describe"); common(ds); ds.add_argument("--account", default=None); ds.add_argument("--rows", type=int, default=40)
    ds.add_argument("--shape", action="store_true", help="leave out every text taken from the workbook (headers, labels), so the output names no counterparty")
    ds.add_argument("--propose", default=None, metavar="ITEM[,CATEGORY]", help="the labels with this item (and category) column, e.g. C,B; applies nothing")
    ds.set_defaults(fn=cmd_describe)
    sv = sub.add_parser("survey"); common(sv); model_args(sv)
    sv.add_argument("--trail", action="store_true", help="every step the graph took, with the check after it")
    sv.add_argument("--ask", action="store_true", help="a model supervises the survey (search, read, done): a few calls, paid. Without it nothing is asked")
    sv.add_argument("--explore", action="store_true", help="with --ask: the agent's own hands on the workbook (grep, stages, read, bind), as agent.explore does")
    sv.add_argument("--steps", type=int, default=None, help="with --ask: the most replies the model may take (default agent.survey_steps in config.yml, 32)")
    sv.set_defaults(fn=cmd_survey)
    stt = sub.add_parser("state"); common(stt); stt.set_defaults(fn=cmd_state)
    fd = sub.add_parser("findings"); common(fd); model_args(fd)
    fd.add_argument("--steps", type=int, default=None, help="the most replies the agent may take (default agent.findings_steps in config.yml, 24)")
    fd.add_argument("--survey", action="store_true", help="run step 2's survey with a model first (paid), as the app does when agent.survey is on; without it the free survey")
    fd.add_argument("--explore", action="store_true", help="the agent's own hands on the workbook and the shared state, as agent.explore does")
    fd.set_defaults(fn=cmd_findings)
    a = sub.add_parser("ask"); common(a); model_args(a); a.add_argument("question"); session_arg(a); a.set_defaults(fn=cmd_ask)
    e = sub.add_parser("edit"); common(e); model_args(e); e.add_argument("instruction")
    e.add_argument("--account", default=None, help="required without --session; with one, the account of the last answer")
    session_arg(e); e.add_argument("--out", default=None)
    e.add_argument("--export", action="store_true"); e.set_defaults(fn=cmd_edit)
    c = sub.add_parser("chat"); common(c); model_args(c); session_arg(c); c.set_defaults(fn=cmd_chat)
    r = sub.add_parser("report"); common(r); model_args(r); session_arg(r, required=True); r.add_argument("--request", default="")
    r.add_argument("--account", default=None); r.add_argument("--export", action="store_true"); r.add_argument("--out", default=None); r.set_defaults(fn=cmd_report)
    cs = sub.add_parser("candidates"); common(cs); session_arg(cs, required=True); cs.set_defaults(fn=cmd_candidates)
    ac = sub.add_parser("accept"); common(ac); session_arg(ac, required=True); ac.add_argument("--account", required=True); ac.set_defaults(fn=cmd_accept)
    ex = sub.add_parser("export"); common(ex); session_arg(ex, required=True); ex.add_argument("--out", default=None); ex.set_defaults(fn=cmd_export)
    ss = sub.add_parser("session"); ss.add_argument("action", choices=["show"]); ss.add_argument("file"); ss.add_argument("--json", action="store_true")
    ss.set_defaults(fn=cmd_session)
    d = sub.add_parser("diff"); common(d); d.add_argument("--baseline-deck", default="", help="a deck exported by this tool"); d.set_defaults(fn=cmd_diff)
    k = sub.add_parser("deck"); common(k); k.add_argument("--deck", required=True)
    k.add_argument("--update", action="store_true"); k.add_argument("--out", default=None); k.set_defaults(fn=cmd_deck)
    t = sub.add_parser("strip"); t.add_argument("deck"); t.add_argument("--out", default=None); t.set_defaults(fn=cmd_strip)
    argv = list(sys.argv[1:] if argv is None else argv)
    args = ap.parse_args(["book", "--pages-only"] + argv[1:] if argv and argv[0] == "pages" else argv)      # `pages DATABOOK` is `book DATABOOK --pages-only`
    started = time.perf_counter()
    args.folder = None
    if getattr(args, "databook", None) and os.path.isdir(args.databook):
        args.folder = args.databook
        args.databook, said = _databook_in(args.databook)
        print(said)
        if not args.databook:
            return 2
    pages = bool(getattr(args, "pages_only", False) or getattr(args, "nav_qoe", False))
    if args.folder and pages and not getattr(args, "original", None):         # the team's report is in the folder with the databook: nothing to name
        args.original, said = _original_in(args.folder)
        print(said)
    tee = None
    if args.folder and pages:
        tee = _Tee(sys.stdout, os.path.join(args.folder, PAGES_PREFIX + "result.txt"))
        sys.stdout = tee
    failed = False
    try:
        code = args.fn(args)
    except Exception as exc:                                        # noqa: BLE001
        print(f"ERROR: {type(exc).__name__}: {exc}")
        failed, code = True, 1
    finally:
        if tee is not None:
            sys.stdout = tee.stream
            tee.close()
            print(f"(all of this is also in {tee.file.name})")
    if failed:
        return 1
    if args.cmd in ("summary", "diff", "deck", "candidates", "accept", "export", "session"):
        print(f"({time.perf_counter() - started:.1f}s, no model call)")
    return code


if __name__ == "__main__":
    sys.exit(main())
