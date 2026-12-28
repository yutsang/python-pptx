"""What the tests of the offline gate share.

Every test here runs with no provider and no network. `OfflineCase` gives each test its own data folder, points the product away from any
config.yml and template of the machine (so a private setting can neither help nor break a test), sets FDD_AGENTIC_OFFLINE=1, refuses any
socket that leaves the machine, and fails the test in tearDown if a provider was attempted. The model's place is taken by a scripted policy
that goes through the product's own entry (product.run_report), the real provider adapter, the real tool registry and the real session.

`Script` lets a policy be written as a generator: it yields a turn and is sent what the tools answered, so its next step is a decision on the
results and not a fixed list of answers."""
from __future__ import annotations

import hashlib
import json
import os
import pickle
import shutil
import socket
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, Iterator, List, Optional

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from fdd_utils import offline, product                                      # noqa: E402
from fdd_utils.demo.databook import build_demo_databook                     # noqa: E402
from fdd_utils.runtime.budget import Budget                                 # noqa: E402
from fdd_utils.runtime.provider import Provider, ScriptedBackend, ToolCall  # noqa: E402
from fdd_utils.runtime.scripted import call, say                            # noqa: E402,F401
from fdd_utils.sources.session import SourceSession                         # noqa: E402
from fdd_utils.tools import build_registry                                  # noqa: E402

_ENV = ("FDD_AGENTIC_DATA", "FDD_AGENTIC_OFFLINE", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_HOME", "FDD_AGENTIC_SYNC",
        "FDD_RESPONSE_CACHE")
_LOCAL = ("127.0.0.1", "::1", "localhost", "0.0.0.0")
_REAL_CONNECT = socket.socket.connect
_network: List[str] = []


def _guarded_connect(self: socket.socket, address: Any) -> Any:
    """A socket may stay on the machine (the event loop of a test runner pairs sockets through the loopback on Windows); anything else is the
    network, and an offline test does not go there."""
    host = address[0] if isinstance(address, tuple) and address else address
    if isinstance(host, (bytes, bytearray)) or (isinstance(host, str) and (host in _LOCAL or not isinstance(address, tuple))):
        return _REAL_CONNECT(self, address)
    _network.append(str(address))
    raise AssertionError(f"an offline test tried to reach the network: {address!r}")


# -- a databook built once, a workbook read once ------------------------------------------------------------------------------------
#
# 2026-12-22: nearly every test built the same databook and read it, 1.5 to 2 seconds each time: that was most of the gate's time. A databook
# of the same options is now built once, and a workbook of the same bytes is read once with the same arguments. Every test is handed its own
# copy of both, so nothing a test does to what was read reaches another. The reading is the product's own, every different workbook is still
# read, and test_financial_safety.Reading holds that two readings of one workbook are the same. The gate's processes share a folder
# (FDD_GATE_SHARED, made and removed by run_gate.py), so that each is built and read once for all of them.

_KEPT: Dict[str, bytes] = {}
_REAL_LOAD = SourceSession.__dict__["load"].__func__


def _keep(key: str, data: bytes) -> bytes:
    _KEPT[key] = data
    shared = os.environ.get("FDD_GATE_SHARED")
    if shared and not (Path(shared) / key).exists():
        mine = Path(shared) / f"{key}.{os.getpid()}"
        mine.write_bytes(data)
        try:
            os.replace(mine, Path(shared) / key)
        except OSError:                                                      # Windows, when another process has just put the same there and a third has it open
            pass
    return data


def _kept(key: str) -> Optional[bytes]:
    shared = os.environ.get("FDD_GATE_SHARED")
    if key not in _KEPT and shared:
        try:
            _KEPT[key] = (Path(shared) / key).read_bytes()
        except OSError:                                                      # not there, or being put there: it is made once more
            pass
    return _KEPT.get(key)


def _key(kind: str, *parts: Any) -> str:
    return f"{kind}-{hashlib.sha256(repr(parts).encode('utf-8')).hexdigest()}"


def _read_once(cls: Any, workbook: str, **how: Any) -> SourceSession:
    if how.get("financials_from") or how.get("extraction") is not None:      # a second workbook, or a reading made elsewhere: read as it comes
        return _REAL_LOAD(cls, workbook, **how)
    key = _key("reading", hashlib.sha256(Path(workbook).read_bytes()).hexdigest(), os.path.basename(workbook), sorted((k, repr(v)) for k, v in how.items() if v or v == []))
    data = _kept(key)
    if data is None:
        data = _keep(key, pickle.dumps(_REAL_LOAD(cls, workbook, **how), protocol=4))
    source = pickle.loads(data)
    source.workbook_path = source.load_params["workbook"] = workbook         # the one thing in a reading that says where the file lies
    return source


SourceSession.load = classmethod(_read_once)                                 # type: ignore[assignment]


def read_afresh(workbook: str, **how: Any) -> SourceSession:
    return _REAL_LOAD(SourceSession, workbook, **how)


class Results(list):
    """What one turn's tool calls answered, in the order they were called; `note` is what the runner said when there was no result to give."""
    note: str = ""


def results_of_last_turn(view: List[Dict[str, Any]]) -> Results:
    last = max((i for i, e in enumerate(view) if e.get("role") == "assistant"), default=-1)
    out = Results(e.get("result") or {} for e in view[last + 1:] if e.get("role") == "tool")
    out.note = "\n".join(str(e.get("text") or "") for e in view[last + 1:] if e.get("role") == "user")
    return out


class Script:
    """A scripted model written as a generator function `play(first_view)`. Each `yield say(...)` is one turn; the value sent back is the
    Results of that turn. When the generator ends, `then` (another policy, usually the demo analyst) takes the rest of the report; with no
    `then` the model stops calling tools, which the runner reports as it would for a real model."""

    def __init__(self, play: Callable[[List[Dict[str, Any]]], Iterator[Dict[str, Any]]], then: Optional[Callable[..., Dict[str, Any]]] = None,
                 name: str = "test-script"):
        self.play, self.then, self.name = play, then, name
        self._gen: Optional[Iterator[Dict[str, Any]]] = None
        self._over = False
        self.turns = 0

    def __call__(self, view: List[Dict[str, Any]], tools: List[str]) -> Dict[str, Any]:
        self.turns += 1
        if not self._over:
            try:
                if self._gen is None:
                    self._gen = self.play(view)
                    return next(self._gen)
                return self._gen.send(results_of_last_turn(view))            # type: ignore[union-attr]
            except StopIteration:
                self._over = True
        return self.then(view, tools) if self.then is not None else say("Nothing more to do.")


class OfflineCase(unittest.TestCase):
    maxDiff = None
    #: the company a person names when a report is started; '' leaves it to the workbook, which settles it only while it names one company
    entity = ""

    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="fdd-agentic-test-"))
        self._env = {k: os.environ.get(k) for k in _ENV}
        os.environ["FDD_AGENTIC_DATA"] = str(self.tmp / "data")
        os.environ["FDD_AGENTIC_CONFIG"] = str(self.tmp / "no-config.yml")
        os.environ["FDD_AGENTIC_TEMPLATE"] = str(self.tmp / "no-template.pptx")
        os.environ["FDD_AGENTIC_OFFLINE"] = "1"
        os.environ.pop("FDD_AGENTIC_HOME", None)
        os.environ.pop("FDD_RESPONSE_CACHE", None)
        offline.reset()
        del _network[:]
        socket.socket.connect = _guarded_connect                             # type: ignore[method-assign]
        self.addCleanup(self._restore)

    def _restore(self) -> None:
        socket.socket.connect = _REAL_CONNECT                                # type: ignore[method-assign]
        for key, value in self._env.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
        shutil.rmtree(self.tmp, ignore_errors=True)

    def tearDown(self) -> None:
        self.assertEqual(offline.attempts(), 0, "a provider was attempted in an offline test")
        self.assertEqual(_network, [], "the network was reached in an offline test")

    # -- building ---------------------------------------------------------------------------------------------------------------

    def book(self, name: str = "databook.xlsx", **options: Any) -> str:
        path = self.tmp / name
        key = _key("databook", sorted((k, repr(v)) for k, v in options.items()))
        data = _kept(key)
        if data is None:
            _keep(key, Path(build_demo_databook(str(path), **options)).read_bytes())
        else:
            path.write_bytes(data)
        return str(path)

    def session(self, book: Optional[str] = None, **options: Any) -> Any:
        options.setdefault("include_bridges", True)
        options.setdefault("entity", self.entity)
        return product.start_report(book or self.book(), **options)

    # -- running ----------------------------------------------------------------------------------------------------------------

    def provider(self, policy: Any, protocol: str = "native") -> Provider:
        return Provider(ScriptedBackend(policy, name=getattr(policy, "name", "test-script"), native_tools=(protocol == "native")), protocol=protocol)

    def run_agent(self, session: Any, policy: Any, *, protocol: str = "native", budget: Optional[Budget] = None, sections: Optional[List[str]] = None,
                  instructions: Optional[str] = None) -> Dict[str, Any]:
        """One run of the agent over the session, through the product's entry, with `policy` in the model's place."""
        return product.run_report(session, provider=self.provider(policy, protocol), budget=budget, sections=sections, instructions=instructions)

    def tool(self, session: Any, name: str, /, **args: Any) -> Dict[str, Any]:   # positional: a tool may take an argument called `name`
        """One tool call through the registry, as the loop makes it: what the model would be shown."""
        self._calls = getattr(self, "_calls", 0) + 1
        registry = getattr(self, "_registry", None) or build_registry()
        self._registry = registry
        return registry.run(session, ToolCall(id=f"t{self._calls}", name=name, args=args), turn=0).wire()

    def refused(self, result: Dict[str, Any], code: str, inside: bool = False) -> None:
        """The call was refused with `code`: by the tool itself, or (inside=True) for a paragraph of a section that was then not written."""
        self.assertFalse(result.get("ok"), f"expected a refusal {code}, got {json.dumps(result, ensure_ascii=False)[:400]}")
        text = json.dumps(result, ensure_ascii=False)
        if inside:
            self.assertEqual(result["error"]["code"], "NOT_WRITTEN", text[:400])
            self.assertIn(code, text, text[:600])
        else:
            self.assertEqual(result["error"]["code"], code, text[:400])

    # -- reading ----------------------------------------------------------------------------------------------------------------

    @staticmethod
    def calls(session: Any, tool: Optional[str] = None) -> List[Dict[str, Any]]:
        return [row for row in session.trace if tool is None or row["tool"] == tool]

    @staticmethod
    def tools_used(session: Any) -> List[str]:
        return [row["tool"] for row in session.trace]

    @staticmethod
    def results(session: Any, tool: str) -> List[Dict[str, Any]]:
        """What `tool` answered, call by call, as the conversation holds it (what the model was shown)."""
        return [e.get("result") or {} for e in session.conversation if e.get("role") == "tool" and e.get("name") == tool]

    @staticmethod
    def events(session: Any, event: Optional[str] = None) -> List[Dict[str, Any]]:
        path = Path(session.folder) / "events.jsonl"
        rows = [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line.strip()] if path.exists() else []
        return [row for row in rows if event is None or row.get("event") == event]

    @staticmethod
    def snapshot(session: Any) -> Dict[str, Any]:
        """Every section as it stands: paragraphs (id, who, revision, text), remarks, open items, table choice."""
        return {key: {"paragraphs": [(p.id, p.by, p.revision, p.rendered) for p in section.paragraphs], "remarks": [dict(r) for r in section.remarks],
                      "open_items": list(section.open_items), "table": section.table, "skipped": section.skipped}
                for key, section in session.report.sections.items()}

    @staticmethod
    def text(session: Any, section: str) -> str:
        return " ".join(p.rendered for p in session.report.sections[section].paragraphs)

    @staticmethod
    def codes(findings: List[Dict[str, Any]], severity: Optional[str] = None) -> List[str]:
        return sorted({str(f.get("code")) for f in findings if severity is None or f.get("severity") == severity})


def rewrite(path: str, sheet: str, change: Callable[[Any], None]) -> str:
    """Have `change` alter a sheet of a saved databook in the file's own XML: openpyxl would do it by loading and saving the book, which drops the stored value
    of every formula."""
    import zipfile
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        members = {name: z.read(name) for name in z.namelist()}
    names = [s.get("name") for s in etree.fromstring(members["xl/workbook.xml"]).iter("{*}sheet")]
    member = f"xl/worksheets/sheet{names.index(sheet) + 1}.xml"             # openpyxl numbers them in the workbook's order
    tree = etree.fromstring(members[member])
    change(tree)
    members[member] = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in members.items():
            z.writestr(name, data)
    return path


def hide(path: str, sheet: str, rows: Iterable[int] = (), cols: str = "", **mark: str) -> str:
    """Have a saved databook hide rows (1-based) and columns ("G", "B,L") of a sheet. `mark` is the attribute written, hidden="1" unless told (ht="0")."""
    from lxml import etree
    from openpyxl.utils import column_index_from_string
    mark = mark or {"hidden": "1"}

    def change(tree: Any) -> None:
        wanted = set(rows)
        for row in tree.iter("{*}row"):
            if int(row.get("r")) in wanted:
                row.attrib.update(mark)
                wanted.discard(int(row.get("r")))
        assert not wanted, f"rows {sorted(wanted)} of '{sheet}' hold no cell, so the file does not write them"
        numbers = [column_index_from_string(c) for c in cols.split(",") if c]
        if numbers:
            data = tree.find("{*}sheetData")
            box = tree.find("{*}cols")
            if box is None:
                box = etree.Element(data.tag.replace("sheetData", "cols"))
                data.addprevious(box)
            kept = [c for c in box if int(c.get("min")) not in numbers]
            made = [etree.Element(data.tag.replace("sheetData", "col"), min=str(n), max=str(n), width="9", **mark) if "width" not in mark else
                    etree.Element(data.tag.replace("sheetData", "col"), min=str(n), max=str(n), **mark) for n in numbers]
            box[:] = sorted(kept + made, key=lambda c: int(c.get("min")))
    return rewrite(path, sheet, change)


def deck_text(path: str) -> List[List[str]]:
    """Every paragraph of every text frame, per slide."""
    from pptx import Presentation
    out: List[List[str]] = []
    for slide in Presentation(path).slides:
        lines: List[str] = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                lines += ["".join(r.text for r in p.runs) for p in shape.text_frame.paragraphs if p.runs]
        out.append(lines)
    return out


def deck_tables(path: str) -> List[List[List[List[str]]]]:
    """Every native table per slide, as rows of cell text."""
    from pptx import Presentation
    out = []
    for slide in Presentation(path).slides:
        out.append([[[cell.text for cell in row.cells] for row in shape.table.rows] for shape in slide.shapes if getattr(shape, "has_table", False)])
    return out


RED, ORANGE, BLUE = "C8102E", "D55E00", "0072B2"       # the renderer's own: no longer holds / for a person to read / the agent's inference


def run_colours(path: str) -> List[Dict[str, Any]]:
    """Runs of the commentary boxes that carry a colour of their own (a mark), as {"slide", "text", "rgb"}."""
    from pptx import Presentation
    out: List[Dict[str, Any]] = []
    for number, slide in enumerate(Presentation(path).slides, start=1):
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    try:
                        rgb = run.font.color.rgb if run.font.color is not None and run.font.color.type is not None else None
                    except Exception:                                        # noqa: BLE001 -- a theme colour has no rgb
                        rgb = None
                    if rgb is not None:
                        out.append({"slide": number, "text": run.text, "rgb": str(rgb)})
    return out
