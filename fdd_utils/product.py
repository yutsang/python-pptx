"""The product's own entry: what the command line and the page both call.

    open_workbook    what a workbook offers before a report is started (entities, Financials sheets, language)
    names_in         the names its tables are titled with, and whether a person has to say which of them the report is on
    start_report     read the workbook into a new Report Session (no model)
    run_report       the agent writes, or continues, or rewrites the sections a person names (the one place a model is called)
    export_report    the deck of a session as it stands, with its delivery and lineage sidecars (no model)
    add_remark, type_paragraph, accept_mark    what a person does to a report; no tool of the agent reaches these

One model serves a whole run: the one the person chose. Where it cannot be reached the run stops and says so; nothing here falls back to
another model, and the offline scripted analyst is used only when it is chosen by name."""
from __future__ import annotations

import os
import re
import secrets
import shutil
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Dict, Iterator, List, Optional, Sequence

from . import paths
from .report.session import ReportSession, list_sessions
from .report.state import ACCOUNT, BODY, SUMMARY, SUMMARY_KEYS, Paragraph
from .runtime.budget import Budget

OFFLINE_DEMO = "offline-demo"
#: what a real model is sent unless config.yml's agent.model_settings says otherwise. The copied client's own defaults (temperature 0.7,
#: 2,000 tokens of reply) were set for one paragraph per request; a turn of this agent may hold several tool calls with a section each, and
#: a report's figures should not move with the dice. Neither value has been tried on a real gateway yet (docs/LIMITS.md).
MODEL_SETTINGS = {"temperature": 0.1, "max_tokens": 8000}
OFFLINE_DEMO_LABEL = "Offline analyst (no model)"


class ProductError(Exception):
    """Something the person can put right: a missing key, an unknown model, a file that is not there."""


@contextmanager
def _said_plainly() -> Iterator[None]:
    """What stops the reading of a workbook and is for the person to settle (which of its companies the report is on, a file whose hidden rows cannot
    be read) reaches them as that sentence, with no exception's name in front of it."""
    from .report.session import SavedElsewhere
    from .workbook.scope import EntityError
    from .workbook.visibility import HiddenMarksError, HiddenSheetError
    try:
        yield
    except (EntityError, HiddenMarksError, HiddenSheetError, FileNotFoundError, SavedElsewhere) as exc:
        raise ProductError(str(exc)) from exc


@contextmanager
def _changing(session: ReportSession, section: str = "") -> Iterator[None]:
    """A person's change of a report: made on the report as it was last saved, wherever that was, and saved before anybody else may change it. `section` is one whose
    text the change is about: when another window wrote it since, the person has not read what they would be accepting or replacing."""
    says = lambda: [(p.id, p.rendered) for p in _section(session, section).paragraphs] if section else []
    with _said_plainly():
        session.hold()
        try:
            read = says()
            if session.catch_up() and says() != read:
                raise ProductError(f"{section} was changed in another window or program since it was opened here, and nothing was done. It is shown as it reads now")
            yield
            session.save()
        finally:
            session.release()


# -- configuration and models ---------------------------------------------------------------------------------------------------

def load_config() -> Dict[str, Any]:
    from .financial_common import load_yaml_file
    path = paths.config_path()
    if not path.exists():
        return {}
    try:
        return load_yaml_file(str(path)) or {}
    except Exception as exc:                                                 # noqa: BLE001
        raise ProductError(f"config.yml could not be read ({type(exc).__name__}: {exc}): compare it with config.example.yml") from exc


#: provider blocks of config.yml the page does not offer (it lists what the first product's page lists: workbench, dashscope, local)
BY_NAME_ONLY = ("deepseek", "openai")


def model_choices(config: Optional[Dict[str, Any]] = None, *, command_line: bool = False) -> List[Dict[str, Any]]:
    """The models a person can pick: every chat model the config lists (ready or not, as the old page showed them) and the offline analyst.
    `command_line` adds a filled-in deepseek or openai block, which the page does not list: a machine whose only key is one of those can
    still run a report by naming it (`--model deepseek`). It is never the default and never chosen in another model's place."""
    from .ai import is_provider_ready, list_model_choices
    config = load_config() if config is None else config
    choices = [dict(c) for c in list_model_choices(config)]
    if command_line:
        for provider in BY_NAME_ONLY:
            if is_provider_ready(config, provider):
                name = str((config.get(provider) or {}).get("chat_model") or "").strip()
                choices.append({"key": f"{provider}::{name or 'default'}", "model_type": provider, "model_name": name or None,
                                "label": f"{name or provider} ({provider}, by name from the command line)", "ready": True, "listed": False})
    choices.append({"key": OFFLINE_DEMO, "model_type": OFFLINE_DEMO, "model_name": None, "label": OFFLINE_DEMO_LABEL, "ready": True, "listed": True})
    return choices


def page_model_choices(config: Optional[Dict[str, Any]] = None) -> List[Dict[str, Any]]:
    """What the page's model list holds. The scripted analyst is offered only where no model can be called (no provider is configured, or the
    offline switch is on): on a machine with a model it is not a choice a person writing a report needs (the owner, 2026-12-22). From the
    command line it is still reached by name (`demo`, `--model offline-demo`)."""
    from . import offline
    choices = model_choices(config)
    if not offline.offline() and any(c["ready"] for c in choices if c["key"] != OFFLINE_DEMO):
        choices = [c for c in choices if c["key"] != OFFLINE_DEMO]
    return choices


def default_model(config: Optional[Dict[str, Any]] = None) -> str:
    """The model a new report starts on: the config's default when its provider is configured; otherwise the first configured one; the
    offline analyst only when no provider is configured at all (a machine that has no key yet can still be tried end to end)."""
    from .ai import default_model_choice_key
    config = load_config() if config is None else config
    choices = [c for c in model_choices(config) if c["key"] != OFFLINE_DEMO]
    key = default_model_choice_key(config, choices) if choices else None
    by_key = {c["key"]: c for c in choices}
    if key and by_key.get(key, {}).get("ready"):
        return key
    ready = [c["key"] for c in choices if c.get("ready")]
    return ready[0] if ready else OFFLINE_DEMO


def make_provider(model: str, language: str = "Eng", config: Optional[Dict[str, Any]] = None) -> Any:
    """The provider of one run. `model` is a key of model_choices ("dashscope::qwen-plus", "local::default", "offline-demo")."""
    from .runtime.provider import Provider, ScriptedBackend, provider_for
    key = str(model or "").strip()
    if key == OFFLINE_DEMO:
        from .runtime.scripted import DemoAnalyst
        return Provider(ScriptedBackend(DemoAnalyst(), name="offline-demo-analyst"))
    config = load_config() if config is None else config
    by_key = {c["key"]: c for c in model_choices(config, command_line=True)}
    choice = by_key.get(key)
    if choice is None and "::" not in key:
        choice = next((c for c in by_key.values() if c["model_type"] == key), None)        # a bare provider name: its first listed model
    if choice is None:
        raise ProductError(f"'{model}' is not a model of config.yml. Choices: {', '.join(by_key) or 'none'}")
    if not choice.get("ready"):
        raise ProductError(f"{choice['label']} is not configured: set its api_base and api_key in {paths.config_path()} (config.example.yml shows the keys). "
                           "The run was not sent to another model.")
    settings = {**MODEL_SETTINGS, **dict(((config.get("agent") or {}).get("model_settings") or {}))}
    try:
        return provider_for(config, choice["model_type"], choice.get("model_name"), language, settings=settings, config_path=str(paths.config_path()))
    except (ModuleNotFoundError, ValueError) as exc:                          # the provider's SDK is not installed on this machine (ai/client.py says which), or its block holds what cannot be used
        raise ProductError(str(exc)) from exc


# -- a workbook, before a report --------------------------------------------------------------------------------------------------

def keep_upload(name: str, data: bytes) -> str:
    """A workbook the page received, kept in the product's own uploads folder under a name that holds its content hash, so that a session
    written from it can be opened again."""
    import hashlib
    digest = hashlib.sha256(data).hexdigest()[:12]
    stem, suffix = os.path.splitext(os.path.basename(str(name)))
    safe = "".join(ch if ch.isalnum() or ch in " ._-()" else "_" for ch in stem).strip() or "workbook"
    path = paths.uploads_dir() / f"{safe}__{digest}{suffix or '.xlsx'}"
    if not path.exists():
        path.write_bytes(data)
    return str(path)


def open_workbook(workbook: str) -> Dict[str, Any]:
    """Entities, Financials sheets and the detected language of a workbook: what the page offers before Process."""
    from .workbook import build_workbook_preflight, detect_databook_language, extract_entity_names_from_preflight, get_financial_sheet_options
    from .workbook.titles import is_a_company
    if not os.path.exists(str(workbook)):
        raise ProductError(f"there is no workbook at {workbook}")
    out: Dict[str, Any] = {"workbook": str(workbook), "entities": [], "financials_sheets": [], "language": "Eng"}
    preflight: Dict[str, Any] = {}
    try:
        preflight = build_workbook_preflight(str(workbook))
        # a remark written "cut-off - 30 September" names no company; three of five real databooks have one, and the page filled the date in
        out["entities"] = [str(x) for x in (extract_entity_names_from_preflight(preflight) or []) if is_a_company(str(x))]
    except Exception as exc:                                                 # noqa: BLE001 -- a workbook whose entities cannot be listed still takes a typed name
        out["entities_error"] = f"{type(exc).__name__}: {exc}"
    try:
        out["financials_sheets"] = [str(x) for x in (get_financial_sheet_options(preflight) or [])]
    except Exception as exc:                                                 # noqa: BLE001
        out["financials_error"] = f"{type(exc).__name__}: {exc}"
    try:
        detected = str(detect_databook_language(str(workbook)) or "")
        out["language"] = "Chn" if detected.strip() in ("Chi", "Chn", "chinese", "Chinese") else "Eng"
    except Exception:                                                        # noqa: BLE001
        pass
    return out


def names_in(workbook: str, typed: str = "", own: Optional[Sequence[str]] = None, *, sheet: Optional[str] = None, financials_from: Optional[str] = None,
             financials_sheet: Optional[str] = None) -> Dict[str, Any]:
    """Whose the tables of a workbook are, as far as it says (workbook/scope.py::settle), for a person to look at before a report is started.

    names      the names its tables are titled with: {name, tabs, tables, shown}, the one on most tables first
    ask        whether a person has to say which of them are the report's (`own` of start_report); `typed` is a name a person wrote, and settles it when it is one of them
    company    the workbook's own name for the company when nothing has to be asked, '' when it has none
    suggested  the one it most likely is when a person is asked: a suggestion, passed on to nothing
    beside     names in the headings of the company's own tables: its group's, or no company's at all ("Alder Group - Databook"); then a person has to say that too
    financials the Financials sheet that is this company's alone, when exactly one is (of `own` when it is given)

    A name that stands only where a sheet hides it is listed with shown False, and never offered as the company's: the agent would be told it."""
    from .workbook import scope
    named = financials_sheet if financials_from else sheet
    with _said_plainly():
        found = scope.companies(workbook, typed, named, financials_from)
        beside: Sequence[str] = ()
        try:
            company, ask = scope.settle(workbook, typed, None, named, financials_from)[1], False
        except scope.EntityError as exc:
            company, ask, beside = "", True, exc.beside
        likely = scope.suggested(workbook, found, named, financials_from) if ask else ""
        return {"names": [c._asdict() for c in found], "ask": ask, "company": company, "suggested": likely if any(c.name == likely and c.shown for c in found) else "",
                "beside": [n for n in beside if any(c.name == n and c.shown for c in found)],
                "financials": scope.financials_of(workbook, (own if ask else None) or company or likely) or ""}


# -- a report -----------------------------------------------------------------------------------------------------------------

def start_report(workbook: str, *, entity: str = "", sheet: Optional[str] = None, financials_from: Optional[str] = None, financials_sheet: Optional[str] = None,
                 language: Optional[str] = None, project: str = "", include_bridges: bool = True, instructions: str = "",
                 template: Optional[str] = None, own: Optional[Sequence[str]] = None) -> ReportSession:
    """Read the workbook into a new Report Session and save it. Calls no model. `own` is what a person said of the names the workbook's tables are titled
    with (names_in): the ones whose tables are this report's, [] for none of them; None when nobody was asked. ProductError when it has to be asked."""
    if not os.path.exists(str(workbook)):
        raise ProductError(f"there is no workbook at {workbook}")
    if template and not os.path.exists(str(template)):
        raise ProductError(f"there is no template at {template}")
    with _said_plainly():
        session = ReportSession.start(str(Path(workbook).resolve()), entity=entity, sheet=sheet, financials_from=financials_from, financials_sheet=financials_sheet,
                                      language=language, project=project, include_bridges=include_bridges, own=own)
    session.instructions = str(instructions or "").strip()
    session.template_path = str(Path(template).resolve()) if template else ""
    session.save()
    return session


def open_report(where: Any, *, read_only: bool = False) -> ReportSession:
    with _said_plainly():
        return ReportSession.open(where, read_only=read_only)


def scope_of(session: ReportSession, sections: List[str]) -> List[str]:
    """The sections a partial rewrite may change: the ones the person named, and the summary band of each statement they belong to (a summary
    that quotes a rewritten account has to be able to follow it)."""
    from .tools.report import section_of
    keys: List[str] = []
    for name in sections:
        section = section_of(session, name)
        if section.key not in keys:
            keys.append(section.key)
    for key in list(keys):
        section = session.report.sections[key]
        band = SUMMARY_KEYS.get(section.statement)
        if section.kind == ACCOUNT and band in session.report.sections and band not in keys:
            keys.append(band)
    return keys


def request_limits(config: Dict[str, Any]) -> Dict[str, int]:
    """How large one request may be and how many tokens a run asks for in a minute: what config.yml says, and the product's own number where it says nothing."""
    from .runtime import budget, context
    own = config.get("agent") or {}
    return {"context_limit": int(own.get("context_tokens") or context.DEFAULT_LIMIT), "per_minute": int(own.get("tokens_per_minute") or budget.PER_MINUTE)}


def run_report(session: ReportSession, *, model: Optional[str] = None, sections: Optional[List[str]] = None, instructions: Optional[str] = None,
               budget: Optional[Budget] = None, on_event: Optional[Callable[[Dict[str, Any]], None]] = None, provider: Any = None) -> Dict[str, Any]:
    """Let the agent write the report, go on with it, or rewrite `sections` (and their summary). Returns how the run ended. The session is
    saved after every turn, so a stop of any kind leaves a report that can be opened, exported or continued. No other copy of the report can be
    changed while it goes on, and a second run on it is refused."""
    if session.read_only:
        raise ProductError("this session is open for reading and export only")
    with _said_plainly():
        session.hold()
    try:
        with _said_plainly():
            session.catch_up()
        return _run(session, model, sections, instructions, budget, on_event, provider)
    finally:
        session.release()


def _run(session: ReportSession, model: Optional[str], sections: Optional[List[str]], instructions: Optional[str], budget: Optional[Budget],
         on_event: Optional[Callable[[Dict[str, Any]], None]], provider: Any) -> Dict[str, Any]:
    from .runtime.loop import run_agent
    from .tools import build_registry
    config = load_config()
    if instructions is not None:
        session.instructions = str(instructions).strip()
    session.edit_scope = scope_of(session, sections) if sections else None
    if provider is None:
        provider = make_provider(model or default_model(config), session.language, config)
    budget = budget or Budget.from_config(config)
    with _said_plainly():
        session.follow_workbook()
    from . import usage_ledger
    try:
        with usage_ledger.scope(session=session.id, file=os.path.basename(str(session.source.workbook_path))):
            outcome = run_agent(session, provider, build_registry(), budget, on_event=on_event, **request_limits(config))
        if outcome.get("status") == "submitted" and not sections:
            session.workbook_changed = ""                    # the agent has been through the whole report on the workbook as it reads now
    finally:
        session.edit_scope = None
        session.save()
    return outcome


def export_report(session: ReportSession, output: Optional[str] = None, *, template: Optional[str] = None) -> Dict[str, Any]:
    """The deck of the session as it stands. Calls no model: it checks every paragraph against the workbook as it reads now, renders, measures
    and writes the deck with its .delivery.json and .lineage.json. While a run goes on elsewhere it is the deck of what the run had saved."""
    from .report import render
    from .report.session import SavedElsewhere
    with _said_plainly():
        session.catch_up()
        session.follow_workbook()
    result = render.export(session, output, template_path=template)
    try:
        session.save()
    except SavedElsewhere as exc:                                            # the deck is made; that it was is only not on the report's own list
        session.log("export_not_listed", deck=result.get("deck"), why=str(exc))
    return result


def catch_up(session: ReportSession) -> bool:
    """Take what another window or program did to this report since it was opened here. True when there was something."""
    with _said_plainly():
        return session.catch_up()


def cancel(session_or_folder: Any) -> None:
    """Ask a running agent to stop after the tool call it is in. Works from another thread or process: it is a flag file in the session's folder."""
    folder = Path(getattr(session_or_folder, "folder", session_or_folder))
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "cancel").write_text(time.strftime("%Y-%m-%dT%H:%M:%S"), encoding="utf-8")


# -- a report on the page ---------------------------------------------------------------------------------------------------------

PAGE_KEY = "page_key"


def page_key(session: ReportSession) -> str:
    """The secret in the address of a report's page: with it a page that is refreshed, or opened again tomorrow, finds its report. One for each
    session, kept in its folder. The page lists no reports (the owner, 2026-12-22: nobody may come upon another person's report there), so
    whoever has not been given the address does not reach the report from the page."""
    path = Path(session.folder) / PAGE_KEY
    if not path.exists():
        keep_page_key(session, secrets.token_urlsafe(16))
    return path.read_text(encoding="utf-8").strip()


def keep_page_key(session: ReportSession, key: str) -> None:
    (Path(session.folder) / PAGE_KEY).write_text(str(key), encoding="utf-8")


def report_of_page(key: str) -> Optional[ReportSession]:
    """The saved report whose page has this key in its address; None when there is none."""
    root = paths.sessions_dir()
    for path in root.glob(f"*/{PAGE_KEY}") if key and root.exists() else []:
        if secrets.compare_digest(path.read_text(encoding="utf-8").strip().encode(), str(key).encode()):
            return open_report(path.parent)
    return None


def file_name(path: Any, session: Optional[ReportSession] = None) -> str:
    """A databook's or a deck's name as a person knows it: without the mark keep_upload adds to keep two files of one name apart, and without the
    id of the session a deck was made from."""
    name = os.path.basename(str(path))
    if session is not None:
        name = name.replace(f"-{session.id}", "", 1)
    return re.sub(r"__[0-9a-f]{12}(?=[._]|$)", "", name)


# -- what a person does to a report -------------------------------------------------------------------------------------------------

def _section(session: ReportSession, name: str) -> Any:
    from .tools.report import section_of
    return section_of(session, name)


def add_remark(session: ReportSession, section: str, text: str, *, flag: bool = False, by: str = "") -> Dict[str, Any]:
    """A person's remark on a section. It is kept verbatim with the report, shown to the agent as the person's, and no tool can change it;
    `flag` makes the delivery say that a person wants this section looked at."""
    remark = {"text": str(text or "").strip(), "at": time.strftime("%Y-%m-%dT%H:%M:%S"), "by": by, "flag": bool(flag)}
    if not remark["text"]:
        raise ProductError("the remark is empty")
    with _changing(session):
        _section(session, section).remarks.append(remark)
    return remark


def clear_remarks(session: ReportSession, section: str) -> None:
    with _changing(session):
        _section(session, section).remarks.clear()


def type_paragraph(session: ReportSession, section: str, text: str, *, by: str = "") -> Dict[str, Any]:
    """The person writes the section themselves: their text replaces the section's body and is kept as typed. Python still reads its figures
    against the section's evidence and marks the ones nothing there holds."""
    from .report import checks as K
    with _changing(session, section):
        target = _section(session, section)
        text = str(text or "").strip()
        if not text:
            raise ProductError("the text is empty")
        kept = [p for p in target.paragraphs if p.role != BODY]
        paragraph = Paragraph(id=session.report.next_id(target), text=text, rendered=text, role=BODY, by="person", revision=target.revision + 1)
        paragraph.marks = K.check_person_text(session, target, text)
        target.paragraphs = [paragraph] + kept
        target.skipped = ""
        session.report.touch(target)
        session.touch()
        session.log("typed_by_person", section=target.key, by=by, characters=len(text))
    return {"section": target.key, "paragraph": paragraph.id, "marks": [m for m in paragraph.marks if m["severity"] != "info"]}


def accept_mark(session: ReportSession, section: str, paragraph: str, code: str, *, by: str = "", note: str = "") -> Dict[str, Any]:
    """A person read a sentence marked for review and accepts it as it stands. The acceptance holds for that paragraph's text as it prints now:
    a paragraph written again has to be read again. A blocked paragraph cannot be accepted."""
    with _changing(session, section):
        target = _section(session, section)
        para = next((p for p in target.paragraphs if p.id == str(paragraph)), None)
        if para is None:
            raise ProductError(f"{target.key} has no paragraph {paragraph}")
        mark = next((m for m in para.marks if m.get("code") == code), None)
        if mark is None:
            raise ProductError(f"{target.key} {paragraph} carries no mark {code}")
        if mark.get("severity") != "review":
            raise ProductError(f"{code} is {mark.get('severity')}: only a mark for review can be accepted (a blocked paragraph has to be written again)")
        entry = {"paragraph": para.id, "code": code, "text": para.rendered, "by": by, "note": str(note or "").strip(), "at": time.strftime("%Y-%m-%dT%H:%M:%S")}
        target.accepted = [a for a in target.accepted if not (a.get("paragraph") == para.id and a.get("code") == code)] + [entry]
        session.log("mark_accepted", section=target.key, paragraph=para.id, code=code, by=by)
    return entry


# -- reading a session back ---------------------------------------------------------------------------------------------------------

def trajectory(session: ReportSession, limit: int = 0) -> List[str]:
    """The run as one line per tool call: turn, tool, the argument that names what it was about, and how it ended."""
    lines: List[str] = []
    for row in session.trace[-limit:] if limit else session.trace:
        args = row.get("args") or {}
        about = args.get("section") or args.get("account") or args.get("sheet") or args.get("query") or args.get("kind") or args.get("name") or ""
        extra = ""
        if row["tool"] == "pin_evidence":
            extra = f" {args.get('cells') or ''}"
        elif row["tool"] == "read_cells":
            extra = f" {args.get('cells') or ('row ' + str(args.get('row')))}"
        elif row["tool"] == "compute":
            extra = f" {', '.join(str(r) for r in (args.get('refs') or [])[:4])}"
        lines.append(f"#{row['n']:<3} turn {row['turn']:<3} {row['tool']:<22} {str(about)[:28]:<28}{extra[:26]:<26} {'ok' if row['ok'] else 'refused: ' + str(row.get('code'))}")
    return lines


def summary(session: ReportSession) -> Dict[str, Any]:
    """What a person wants to know about a session at a glance."""
    from .report import checks as K
    check = K.check_report(session)
    last = session.runs[-1] if session.runs else {}
    return {"id": session.id, "folder": str(session.folder), "workbook": os.path.basename(str(session.source.workbook_path)),
            "entity": str(getattr(session.source, "entity_name", "") or ""), "language": session.language, "model": session.model,
            "outcome": dict(session.outcome), "protocol": last.get("protocol"), "turns": last.get("turns"), "tool_calls": len(session.trace),
            "budget": dict(session.budget), "report_check": check["status"], "counts": check["counts"], "sections": check["sections"],
            "exports": [e.get("deck") for e in session.exports]}


def remove_session(session_id: str) -> None:
    """Delete a saved session's folder (the report, its conversation and its trace). The workbook and the exported decks are not touched."""
    folder = paths.sessions_dir() / str(session_id)
    if folder.is_dir() and (folder / "session.json").exists():
        shutil.rmtree(folder)


PAGE_ERRORS = "page_errors.jsonl"


def owners_files(text: str) -> Optional[Dict[str, bytes]]:
    """The usage of this server and its logs, for whoever gives today's code (usage_ledger.admin_code); None for anything else, and always where config.yml
    has no secret (usage_ledger.admin_secret). The page shows nobody another person's report; this is for the one who runs the server and can rarely reach it."""
    from . import usage_ledger
    try:
        if not usage_ledger.admin_code_matches(text, usage_ledger.admin_secret(load_config())):
            return None
    except ProductError:
        return None
    usage_ledger.record_event("admin_unlock")
    return {"usage": usage_ledger.build_usage_report(), "logs": usage_ledger.build_logs_zip()}


def note_error(where: str, error: str, *, session: Any = None, trace: str = "") -> None:
    """Something the page showed a person as an error, written down so that it can be read back (`python -m fdd_utils review`): the page shows it once
    and it is gone with the next click. One line in data/logs/page_errors.jsonl, with the session it belongs to when there is one. Writing it
    never stops the page."""
    import json
    try:
        row = {"where": str(where), "error": str(error)[:1000], "trace": str(trace)[-2000:], "session": str(getattr(session, "id", "") or "")}
        path = paths.logs_dir() / PAGE_ERRORS
        if path.exists():                                                    # the page is drawn again on every click: the same error is one line
            lines = path.read_text(encoding="utf-8").splitlines()
            before = json.loads(lines[-1]) if lines else {}
            if all(before.get(k) == row[k] for k in ("where", "error", "session")):
                return
        with open(path, "a", encoding="utf-8") as handle:
            handle.write(json.dumps({"t": time.strftime("%Y-%m-%dT%H:%M:%S"), **row}, ensure_ascii=False) + "\n")
    except Exception:                                                        # noqa: BLE001
        pass


def page_errors(session_id: str = "", last: int = 5) -> List[Dict[str, Any]]:
    """The errors of `session_id` the page wrote down, and the last few written before any session existed (a workbook that could not be read)."""
    import json
    path = paths.logs_dir() / PAGE_ERRORS
    rows: List[Dict[str, Any]] = []
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            try:
                rows.append(json.loads(line))
            except ValueError:
                continue
    return [r for r in rows if session_id and r.get("session") == session_id] + [r for r in rows if not r.get("session")][-last:]


__all__ = ["OFFLINE_DEMO", "ProductError", "accept_mark", "add_remark", "cancel", "clear_remarks", "default_model", "export_report", "file_name", "keep_page_key",
           "keep_upload", "list_sessions", "load_config", "make_provider", "model_choices", "names_in", "note_error", "open_report", "open_workbook", "page_errors", "page_key",
           "page_model_choices", "remove_session", "report_of_page", "run_report", "scope_of", "start_report", "summary", "trajectory", "type_paragraph"]
