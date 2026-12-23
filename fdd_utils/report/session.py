"""The Report Session: one workbook reading, one report, everything that happened to them, kept in one folder.

    data/sessions/<id>/session.json    the report, the evidence ledger, the conversation, the budget, the outcome
    data/sessions/<id>/events.jsonl    every model turn and every tool call with its result, in order (the tool trace)

A session can be stopped at any point and opened again: the workbook is read again from the same sources, the report and the ledger are put
back, and every paragraph is checked against the workbook as it reads now. Opening a session and exporting it calls no model."""
from __future__ import annotations

import hashlib
import json
import os
import re
import threading
import time
import uuid
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .. import paths
from ..version import code_fingerprint
from .evidence import Evidence
from .state import Paragraph, Report, build_sections

SESSION_VERSION = 1
MAX_LOGGED_RESULT = 20_000


WORKBOOK_CHANGED = ("the workbook file is not the one this report was written from (it changed on disk): every paragraph is checked "
                    "against it as it reads now")


def _now() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%S")


class ReportSession:
    def __init__(self, source: Any, *, language: str, project: str = "", include_bridges: bool = False, session_id: str = "",
                 folder: Optional[Path] = None):
        self.id = session_id or time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
        self.folder = Path(folder) if folder else paths.sessions_dir() / self.id
        self.source = source
        self.language = language
        self.evidence = Evidence(source, language)
        self.report = Report(language=language, entity=str(getattr(source, "entity_name", "") or ""), project=project)
        self.include_bridges = bool(include_bridges)
        self.bridge_notes: List[Dict[str, str]] = []
        self.trace: List[Dict[str, Any]] = []
        self.conversation: List[Dict[str, Any]] = []
        self.conversation_on = ""                       # the reading of the workbook the conversation is about (reading())
        self.budget: Dict[str, Any] = {}
        self.outcome: Dict[str, Any] = {}
        self.runs: List[Dict[str, Any]] = []            # one line per agent run over this session (model, protocol, outcome)
        self.exports: List[Dict[str, Any]] = []
        self.instructions: str = ""                     # what the person asked for in words, shown to the agent as theirs
        self.edit_scope: Optional[List[str]] = None     # the sections a partial rewrite may change (None: all)
        self.put_off: set = set()                       # sections whose text was refused again and again: they wait for the others (comes_later)
        self.read_only = False
        self.state_version = 0
        self.model = ""
        self.template_path = ""
        self.created = _now()
        self.workbook_changed = ""                      # why the workbook is not the one the report was written from, when it is not
        self._prepare_bridges()
        self.report.sections = build_sections(source, include_bridges=self.include_bridges)

    # -- starting and opening ---------------------------------------------------------------------------------------------------

    @classmethod
    def start(cls, workbook: str, *, entity: str = "", sheet: Optional[str] = None, financials_from: Optional[str] = None,
              financials_sheet: Optional[str] = None, language: Optional[str] = None, project: str = "", include_bridges: bool = False,
              mapping_overrides: Optional[Dict[str, str]] = None, layout_overrides: Optional[Dict[str, Dict[str, str]]] = None,
              folder: Optional[Path] = None, own: Optional[Sequence[str]] = None) -> "ReportSession":
        from ..sources.session import SourceSession
        from .render import of_the_reading
        began = time.time()
        source = SourceSession.load(str(workbook), entity=entity, sheet=sheet, financials_from=financials_from, financials_sheet=financials_sheet,
                                    mapping_overrides=mapping_overrides, layout_overrides=layout_overrides, own=own)
        session = cls(source, language=language or str(source.language or "Eng"), project=project, include_bridges=include_bridges, folder=folder)
        session.log("session_started", workbook=os.path.basename(str(workbook)), entity=entity, language=session.language,
                    accounts=len([k for k in source.contracts if not str(k).startswith("__")]), include_bridges=include_bridges, seconds=round(time.time() - began, 1),
                    look_at=[message for _code, severity, message, _account in of_the_reading(session) if severity == "review"])
        return session

    @classmethod
    def open(cls, where: Any, *, read_only: bool = False) -> "ReportSession":
        """A saved session, with the workbook read again. `where` is the session's folder, its session.json, or its id."""
        from ..sources.session import SourceSession
        path = Path(str(where))
        if not path.exists():
            path = paths.sessions_dir() / str(where)
        if path.is_file():
            path = path.parent
        data = json.loads((path / "session.json").read_text(encoding="utf-8"))
        load = dict(data.get("load") or {})
        for name in ("workbook", "financials_from"):
            # a workbook the page received lies in the product's own data folder, and so does the one `demo` makes: a data/ folder that was moved, to another
            # place or another machine, still holds it (2026-12-23, when the product took the name fdd_utils and its data moved with it)
            if load.get(name) and not os.path.exists(str(load[name])):
                called = re.split(r"[\\/]", str(load[name]))[-1]
                load[name] = next((str(folder / called) for folder in (paths.uploads_dir(), paths.output_dir()) if (folder / called).is_file()), load[name])
        if not os.path.exists(str(load.get("workbook") or "")):
            raise FileNotFoundError(f"the workbook this session was written from is not at {load.get('workbook')!r}: put it back, or start a new report")
        source = SourceSession.load(load.pop("workbook"), **load)
        options = data.get("options") or {}
        session = cls(source, language=str(options.get("language") or source.language or "Eng"), project=str(options.get("project") or ""),
                      include_bridges=bool(options.get("include_bridges")), session_id=str(data.get("id") or path.name), folder=path)
        fresh = session.report.sections
        session.report = Report.from_dict(data.get("report") or {})
        for key, section in fresh.items():                                    # a section the workbook has now and the saved report had not
            session.report.sections.setdefault(key, section)
        session.evidence.restore(data.get("evidence"))
        session.evidence.recheck()                                           # the workbook has just been read again
        session.trace = list(data.get("trace") or [])
        session.conversation = list(data.get("conversation") or [])
        session.conversation_on = str(data.get("conversation_on") or "")
        session.budget = dict(data.get("budget") or {})
        session.outcome = dict(data.get("outcome") or {})
        session.runs = list(data.get("runs") or [])
        session.exports = list(data.get("exports") or [])
        session.instructions = str(data.get("instructions") or "")
        session.state_version = int(data.get("state_version") or 0)
        session.model = str(data.get("model") or "")
        session.template_path = str(data.get("template_path") or "")
        session.created = str(data.get("created") or session.created)
        session.read_only = bool(read_only)
        session.put_back()                                                    # a run that died with what it had set aside
        session.workbook_changed = str(data.get("workbook_changed") or "")       # kept until the agent has been through the whole report again
        if any(data.get(name) and data[name] != str(getattr(source.binding, name, "") or "") for name in ("workbook_sha256", "financials_sha256")):
            session.workbook_changed = WORKBOOK_CHANGED
        session.log("session_opened", read_only=read_only, workbook_changed=bool(session.workbook_changed))
        return session

    def _prepare_bridges(self) -> None:
        """The QoE and NAV tables of the workbook, when the person asked for the pages: found by Python (formulas that tie to the Financials and a
        CHECK row that reads 0), each with an evidence contract of its own. A book that has none simply has no such page."""
        self.bridge_notes = []
        if not self.include_bridges:
            return
        source = self.source
        try:
            from ..ai import bridge_contract as BC
            from ..pptx.bridge_slides import hidden_rows_the_totals_add
            from ..sources.explore import frames
            from ..workbook import bridges as B
            located = B.locate(source.workbook_path, frames(source), financials_sheet=str(getattr(source, "financials_sheet", "") or ""))
            source.bridge_located, source.bridges, source.include_bridges = located, dict(located.bridges), True
            binding = source.binding.to_dict() if hasattr(source.binding, "to_dict") else source.binding
            for kind in ("QoE", "NAV"):
                bridge = located.bridges.get(kind)
                if bridge is None:
                    if kind in (located.ambiguous or {}):
                        self.bridge_notes.append({"kind": kind, "code": "BRIDGE_AMBIGUOUS", "severity": "review",
                                                  "message": f"more than one tab reads as the {kind} table; no page was made for it, because choosing one would be a guess"})
                    else:
                        self.bridge_notes.append({"kind": kind, "code": "BRIDGE_NOT_FOUND", "severity": "info", "message": f"no {kind} table was found in the workbook"})
                    continue
                source.contracts[BC.ACCOUNT_OF[kind]] = BC.build_bridge_contract(bridge, kind, binding=binding)
                drawn = sorted(hidden_rows_the_totals_add(bridge))
                if drawn:
                    self.bridge_notes.append({"kind": kind, "code": "BRIDGE_HIDDEN_ROWS", "severity": "info",
                                              "message": f"the {kind} table shows row {', '.join(map(str, drawn))} of '{bridge.sheet}', which the sheet hides: a total adds it up, and "
                                                         "the table would not foot without it. The text of the page does not speak of it"})
        except Exception as exc:                                             # noqa: BLE001 -- the pages are an addition: a book that cannot be searched has none, and says so
            self.bridge_notes.append({"kind": "", "code": "BRIDGE_SEARCH_FAILED", "severity": "review",
                                      "message": f"the workbook could not be searched for the QoE and NAV tables: {type(exc).__name__}: {str(exc)[:160]}"})

    # -- what the registry and the loop call ---------------------------------------------------------------------------------------

    def touch(self) -> None:
        self.state_version += 1

    def may_write(self, section_key: str) -> Optional[str]:
        """Why this section may not be changed now, or None."""
        if self.read_only:
            return "this session is open for reading and export only"
        if self.edit_scope is not None and section_key not in self.edit_scope:
            return (f"this run is a partial rewrite of {', '.join(self.edit_scope)}: '{section_key}' is outside it and stays as it is "
                    "(a summary may be changed when it is in the scope)")
        return None

    def comes_later(self, section_key: str) -> str:
        """Why this section waits until the others are dealt with, or "". Never the last one left, nor the only one a person asked for.

        2026-12-23, and not for the first time: one sentence that was refused ended the report. The model was told that another section could go first, and sent
        the same one again, twelve turns in a run and the first thing in the next, with most of the report not begun. The order of the work is the model's; that the
        rest of the report does not wait for one sentence is not."""
        others = [key for key, section in self.report.sections.items() if not section.dealt_with() and key not in self.put_off and (self.edit_scope is None or key in self.edit_scope)]
        if section_key not in self.put_off or not others:
            return ""
        return (f"what you sent for {section_key} was refused again and again, so it waits until the other sections are dealt with: write the next one now. It is "
                "open again after them")

    def record_tool(self, *, turn: int, tool: str, args: Dict[str, Any], result: Any) -> int:
        number = len(self.trace) + 1
        wire = result.wire()
        text = json.dumps(wire, ensure_ascii=False, default=str)
        self.trace.append({"n": number, "turn": turn, "tool": tool, "args": args, "ok": bool(result.ok), "code": result.code, "ms": result.ms, "chars": len(text)})
        self.log("tool", n=number, turn=turn, tool=tool, args=args, ok=bool(result.ok), code=result.code, ms=result.ms,
                 result=wire if len(text) <= MAX_LOGGED_RESULT else {"cut": f"{len(text)} characters", "head": text[:2000]})
        return number

    def log(self, event: str, **fields: Any) -> None:
        try:
            self.folder.mkdir(parents=True, exist_ok=True)
            with open(self.folder / "events.jsonl", "a", encoding="utf-8") as handle:
                handle.write(json.dumps({"t": _now(), "event": event, **fields}, ensure_ascii=False, default=str) + "\n")
        except Exception:                                                    # noqa: BLE001 -- a log that cannot be written never stops a report
            pass

    # -- cancel: a flag file, so that the page (another thread, another process) can ask ----------------------------------------------

    def request_cancel(self) -> None:
        self.folder.mkdir(parents=True, exist_ok=True)
        (self.folder / "cancel").write_text(_now(), encoding="utf-8")

    def cancel_requested(self) -> bool:
        return (self.folder / "cancel").exists()

    def clear_cancel(self) -> None:
        try:
            (self.folder / "cancel").unlink()
        except FileNotFoundError:
            pass

    # -- reading the workbook again -----------------------------------------------------------------------------------------------

    def follow_workbook(self) -> bool:
        """Read the workbook again when the file is no longer the one this session read (compared by content, so a file that was only
        touched is left alone). True when it was read again. A run and an export both begin here: a report is never checked against, or
        written from, a reading of a file that is no longer there."""
        why = self.source.stale_reason()
        if not why:
            return False
        self.reload()
        self.log("workbook_changed", why=why)
        return True

    def reload(self, *, mapping_overrides: Optional[Dict[str, str]] = None, layout_overrides: Optional[Dict[str, Dict[str, str]]] = None) -> Dict[str, Any]:
        """Read the workbook again (with a mapping {account definition: tab} or a layout the agent proposed, when given). Sections that exist
        now and did not before are added; nothing written is dropped. What was cited before is refused or kept by its identity, ref by ref."""
        source = self.source
        params = dict(source.load_params)
        if mapping_overrides is not None:
            params["mapping_overrides"] = {**(params.get("mapping_overrides") or {}), **mapping_overrides}
        if layout_overrides is not None:
            params["layout_overrides"] = {**(params.get("layout_overrides") or {}), **layout_overrides}
        before, files = set(source.contracts), (source.binding.workbook_sha256, source.binding.financials_sha256)
        as_it_was, source.load_params = source.load_params, params
        try:
            source.refresh()
        except Exception:                                                    # a proposal that breaks the reading is not kept: the session is opened by these again
            source.load_params = as_it_was
            raise
        if files != (source.binding.workbook_sha256, source.binding.financials_sha256):
            self.workbook_changed = WORKBOOK_CHANGED
        self._prepare_bridges()
        fresh = build_sections(source, include_bridges=self.include_bridges)
        added = [k for k in fresh if k not in self.report.sections]
        ordered = {}
        for key, section in fresh.items():
            ordered[key] = self.report.sections.get(key, section)
        for key, section in self.report.sections.items():                    # a section whose account is gone keeps its text; the check says it no longer holds
            ordered.setdefault(key, section)
        self.report.sections = ordered
        self.evidence.recheck()                                              # now, and not at the next check: what is gone cannot be cited in between
        self.touch()
        return {"accounts_added": sorted(set(source.contracts) - before), "accounts_gone": sorted(before - set(source.contracts)), "sections_added": added}

    # -- a run on another reading than the one the agent wrote on -----------------------------------------------------------------------

    def reading(self) -> str:
        """Which reading of the workbook this is: its files, the company it is read for, the code that reads it."""
        binding = self.source.binding
        what = (binding.workbook_sha256, binding.financials_sha256, binding.financials_sheet, list(self.source.ours), code_fingerprint())
        return hashlib.sha256(json.dumps(what, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()[:16]

    def set_aside(self) -> None:
        """Take out of the report, for the length of a run, what the agent wrote on another reading of the workbook and this one does not vouch for: a section
        with a paragraph that no longer holds or that cites nothing, whole, and its open items and the reason it was left, which never cite. It may speak of a
        row the sheet hides since, or of a table found to be another company's, and what stands in the report the tools show to the agent."""
        from . import checks as K
        reading = self.reading()
        for section in [s for s in self.report.sections.values() if s.written_on != reading]:
            mine = [p for p in section.paragraphs if p.by == "agent"]
            gone = any(not p.cites or any(mark["severity"] == "blocked" for mark in K.recheck_paragraph(self, section, p)) for p in mine)
            if gone or section.skipped or section.open_items:
                section.aside = {"paragraphs": [asdict(p) for p in mine] if gone else [], "skipped": section.skipped, "open_items": section.open_items,
                                 "revision": section.revision}
                section.paragraphs = [p for p in section.paragraphs if not gone or p.by != "agent"]
                section.skipped, section.open_items = "", []
                self._report_moved()

    def put_back(self) -> None:
        """The run is over: a section the agent has not written in since holds what it held, and the check says that it no longer stands."""
        for section in self.report.sections.values():
            aside, section.aside = section.aside, {}
            if aside and aside["revision"] == section.revision:
                section.paragraphs = [Paragraph(**p) for p in aside["paragraphs"]] + section.paragraphs
                section.skipped, section.open_items = aside["skipped"], aside["open_items"]
                self._report_moved()

    def _report_moved(self) -> None:
        self.report.revision += 1
        self.report.layout = {}                                              # measured on another text, and its problems quote the sentences they are about

    # -- saving -------------------------------------------------------------------------------------------------------------------

    def to_dict(self) -> Dict[str, Any]:
        source = self.source
        return {
            "version": SESSION_VERSION, "id": self.id, "created": self.created, "saved": _now(), "code": code_fingerprint(),
            "load": dict(source.load_params), "workbook_sha256": str(getattr(source.binding, "workbook_sha256", "") or ""),
            "financials_sha256": str(getattr(source.binding, "financials_sha256", "") or ""),
            "source_version": str(source.source_version),
            "options": {"language": self.language, "project": self.report.project, "include_bridges": self.include_bridges,
                        "entity": str(getattr(source, "entity_name", "") or "")},
            "model": self.model, "template_path": self.template_path, "instructions": self.instructions, "state_version": self.state_version,
            "workbook_changed": self.workbook_changed,
            "report": self.report.to_dict(), "evidence": self.evidence.to_dict(), "trace": self.trace, "conversation": self.conversation,
            "conversation_on": self.conversation_on,
            "budget": self.budget, "outcome": self.outcome, "runs": self.runs, "exports": self.exports,
        }

    def save(self) -> Path:
        """Written beside the file and renamed onto it, so a reader never sees half a session.

        2026-12-22, the first run on the company's machine (Windows) ended on `PermissionError: [WinError 5] Access is denied:
        ...session.json.tmp -> ...session.json`, and the report was lost to that run. Two things can do it there and neither is an error
        of the report: the file being replaced is open somewhere at that moment (the page reads every saved session to list them, once a
        second while a run goes on; a virus scanner opens a file just written), and two saves of one session at once sharing the one
        temporary name (reproduced here by tests/test_runtime.py::SavingASession, where macOS says FileNotFoundError for the same race).
        So: one save at a time in a process, a temporary name of its own for each, and a rename that finds the file busy waits and tries
        again, for about six seconds in all. Which of the two it was on that machine is not known."""
        self.folder.mkdir(parents=True, exist_ok=True)
        path = self.folder / "session.json"
        with _SAVING:
            text = json.dumps(self.to_dict(), ensure_ascii=False, default=str, indent=1)
            temp = self.folder / f"session.json.{os.getpid()}.{threading.get_ident()}.tmp"
            try:
                temp.write_text(text, encoding="utf-8")
                _replace(temp, path)
            finally:
                try:
                    temp.unlink()
                except OSError:                                              # renamed away (the usual case), or still held: nothing to tidy
                    pass
        return path


_SAVING = threading.RLock()
#: how long a rename that finds the file busy waits before each further try (seconds)
_BUSY_WAITS = (0.05, 0.1, 0.2, 0.4, 0.8, 1.0, 1.0, 1.0, 1.5)


def _replace(temp: Path, path: Path) -> None:
    for wait in _BUSY_WAITS:
        try:
            os.replace(temp, path)
            return
        except PermissionError:
            time.sleep(wait)
    os.replace(temp, path)                                                   # the last try: what it raises is what the run is told


def list_sessions(limit: int = 30) -> List[Dict[str, Any]]:
    """The saved sessions, newest first: id, when, workbook, entity, how the last run ended."""
    out: List[Dict[str, Any]] = []
    root = paths.sessions_dir()
    if not root.exists():
        return out
    for folder in sorted((p for p in root.iterdir() if (p / "session.json").exists()), key=lambda p: p.stat().st_mtime, reverse=True)[:limit]:
        try:
            data = json.loads((folder / "session.json").read_text(encoding="utf-8"))
        except Exception:                                                    # noqa: BLE001
            continue
        out.append({"id": data.get("id") or folder.name, "saved": data.get("saved"), "workbook": os.path.basename(str((data.get("load") or {}).get("workbook") or "")),
                    "entity": (data.get("options") or {}).get("entity") or "", "language": (data.get("options") or {}).get("language"),
                    "model": data.get("model") or "", "outcome": (data.get("outcome") or {}).get("status") or "", "folder": str(folder)})
    return out
