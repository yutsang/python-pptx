"""What each suite actually ran, so a gate can run only the suites a change can reach.

A static read of the imports does not work here: importing one module of fdd_utils/agent runs the package's __init__, which imports all of it, so
every suite "depends on" every file (measured 2026-12-11: 47 of 55 suites for a four-function change). This records what ran instead.

    record   one suite (or script) is run with a recorder on. It notes
               * every function (and each module's top level) of the repo whose code started,
               * every other repo file opened (mappings.yml, report_lengths.yml, a playbook, a workbook),
               * every repo script started as a subprocess,
             and, for each, a hash of what it is NOW: a function by its syntax tree (a comment or a blank line is not a change), a file by its bytes.
             A suite that passed leaves ``fdd_utils/output/impact/<suite>.json``; one that failed leaves the old file, so the next
             selection still sees the change it did not pass.
    select   a suite is affected when anything in its record hashes differently now, when it has no record, when the interpreter or a library
             it ran against is another version, or when the runner itself (migration_checks.py, this file) changed.

The reading is of one deterministic run. It does not see a file a test finds by listing a folder, a path made at run time that no open of
the test touched, a clock or a random choice. Those are what ``--full`` is for: run everything, and every record is written again.

Used by migration_checks.py (--record, --affected) and affected_suites.py. No model call.
"""
from __future__ import annotations

import ast
import copy
import hashlib
import json
import os
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
MAP_DIR = ROOT / "fdd_utils" / "output" / "impact"

#: Whole files that, when changed, change every suite: the runner and this recorder.
RUNNER_FILES = ("ad-hoc/workbench/migration_checks.py", "ad-hoc/workbench/impact_map.py", "ad-hoc/workbench/gate_cache.py")

_SKIP = (".venv/", ".git/", "fdd_utils/output/", "logs/", "__pycache__/", ".manus/", "site-packages/")
_MODULE = "<module>"


# ---------------------------------------------------------------------------------------------------------------- hashing

def _sha(data: bytes) -> str:
    return hashlib.sha1(data).hexdigest()[:16]


def file_hash(path: Path) -> Optional[str]:
    try:
        return _sha(path.read_bytes().replace(b"\r\n", b"\n"))
    except OSError:
        return None


def _qualified(tree: ast.AST) -> Tuple[Dict[str, ast.AST], Set[str]]:
    """({qualname: function node} for every function that is not inside another function, {qualname of every class})."""
    functions: Dict[str, ast.AST] = {}
    classes: Set[str] = set()

    def walk(node: ast.AST, prefix: str) -> None:
        for child in ast.iter_child_nodes(node):
            if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)):
                functions[prefix + child.name] = child                      # what is inside it belongs to it
            elif isinstance(child, ast.ClassDef):
                classes.add(prefix + child.name)
                walk(child, prefix + child.name + ".")
            else:
                walk(child, prefix)

    walk(tree, "")
    return functions, classes


class _Hollow(ast.NodeTransformer):
    """A copy of the tree in which every function body is `pass`: what is left is what runs when the module is imported."""

    def visit_FunctionDef(self, node):                       # noqa: N802
        node.body = [ast.Pass()]
        return node

    visit_AsyncFunctionDef = visit_FunctionDef               # noqa: N815


# keyed by the file's CONTENT: the key used to be (path, mtime, size), and a file rewritten with a change of the same length inside the filesystem's time step ("x * 2" to
# "x * 3" on a Windows runner) read as unchanged, so test_impact_map.BlockHashes failed there now and then (seen once on CI)
_cache: Dict[Tuple[str, str], Dict[str, str]] = {}


def block_hashes(path: Path) -> Dict[str, str]:
    """{qualname: hash} for the functions of a file, and `<module>` for its top level (class bodies included, function bodies not)."""
    try:
        raw = path.read_bytes()
        key = (str(path), _sha(raw))
        if key in _cache:
            return _cache[key]
        tree = ast.parse(raw.decode("utf-8", errors="replace"))
    except (OSError, SyntaxError, ValueError):
        return {}
    functions, _ = _qualified(tree)
    out = {name: _sha(ast.dump(node).encode()) for name, node in functions.items()}
    out[_MODULE] = _sha(ast.dump(_Hollow().visit(copy.deepcopy(tree))).encode())
    _cache[key] = out
    return out


def block_of(qualname: str, known: Dict[str, str]) -> str:
    """The block a code object's qualname belongs to: a nested function or a lambda is part of the function around it, a class body or a
    comprehension at the top is part of the module."""
    head = qualname.split(".<locals>")[0]
    if head.startswith("<"):
        return _MODULE
    return head if head in known else _MODULE


# ---------------------------------------------------------------------------------------------------------------- recording

_active: List["Recorder"] = []
_hook_installed = False


def _audit(event: str, args: tuple) -> None:
    if not _active:
        return
    try:
        if event == "open" and args and isinstance(args[0], (str, bytes, os.PathLike)):
            mode = args[1] if len(args) > 1 else None
            flags = args[2] if len(args) > 2 else 0
            if isinstance(mode, str) and any(c in mode for c in "wax+"):
                return                                    # a file the suite writes is its output, not what it depends on
            if mode is None and isinstance(flags, int) and flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND):
                return
            for r in _active:
                r.opened(args[0])
        elif event == "subprocess" and len(args) > 1:
            for r in _active:
                r.spawned(args[1])
    except Exception:
        pass


class Recorder:
    """sys.monitoring (Python 3.12+) for the functions, an audit hook for the files. One recorder is on at a time per process."""

    def __init__(self, root: Path = ROOT):
        self.root = Path(root).resolve()
        self.codes: Set[Tuple[str, str]] = set()
        self.files: Set[str] = set()
        self._tool = None

    def rel(self, name: Any) -> Optional[str]:
        try:
            p = Path(os.fsdecode(name))
            if not p.is_absolute():
                p = Path.cwd() / p
            p = Path(os.path.abspath(p))                 # not resolve(): a symlink inside the repo is its own name
            r = p.relative_to(self.root).as_posix()
        except (ValueError, OSError, TypeError):
            return None
        return None if any(s in r + ("/" if p.is_dir() else "") or r.startswith(s) for s in _SKIP) else r

    def opened(self, name: Any) -> None:
        rel = self.rel(name)
        if rel and not rel.endswith((".py", ".pyc")) and (self.root / rel).is_file():
            self.files.add(rel)

    def spawned(self, argv: Any) -> None:
        try:
            for a in list(argv):
                rel = self.rel(a)
                if rel and rel.endswith(".py"):
                    self.files.add(rel)                   # a script run as a process: the whole file counts
        except TypeError:
            pass

    def start(self) -> "Recorder":
        global _hook_installed
        self.codes.clear()
        self.files.clear()
        mon = sys.monitoring
        for tool in (mon.PROFILER_ID, mon.OPTIMIZER_ID, 4, 3):
            try:
                mon.use_tool_id(tool, "impact_map")
                self._tool = tool
                break
            except ValueError:
                continue
        if self._tool is None:
            raise RuntimeError("no free sys.monitoring tool id")

        root = str(self.root) + os.sep

        def on_start(code, offset):
            name = code.co_filename
            if name.startswith(root):
                self.codes.add((name, code.co_qualname))
            return mon.DISABLE                           # once per code object is enough

        mon.register_callback(self._tool, mon.events.PY_START, on_start)
        mon.set_events(self._tool, mon.events.PY_START)
        if not _hook_installed:
            sys.addaudithook(_audit)
            _hook_installed = True
        _active.append(self)
        return self

    def stop(self) -> Dict[str, Any]:
        mon = sys.monitoring
        if self in _active:
            _active.remove(self)
        mon.set_events(self._tool, 0)
        mon.register_callback(self._tool, mon.events.PY_START, None)
        mon.free_tool_id(self._tool)
        return self.snapshot()

    def snapshot(self) -> Dict[str, Any]:
        """{functions: {file: {block: hash}}, files: {file: hash}} for what was seen, hashed as the files are now."""
        by_file: Dict[str, Set[str]] = {}
        for name, qualname in self.codes:
            rel = self.rel(name)
            if rel is None or not rel.endswith(".py"):
                continue
            known = block_hashes(self.root / rel)
            by_file.setdefault(rel, set()).add(block_of(qualname, known))
        functions = {}
        for rel, blocks in by_file.items():
            known = block_hashes(self.root / rel)
            functions[rel] = {b: known[b] for b in sorted(blocks) if b in known}
        files = {}
        for rel in sorted(self.files | set(RUNNER_FILES)):
            h = file_hash(self.root / rel)
            if h:
                files[rel] = h
        return {"functions": functions, "files": files}


def environment() -> str:
    """The interpreter and the libraries a record was made against. Another version is another record."""
    parts = [sys.version.split()[0]]
    for name in ("pandas", "numpy", "openpyxl", "pptx", "streamlit", "yaml"):
        try:
            module = __import__(name)
            parts.append(f"{name}={getattr(module, '__version__', '?')}")
        except Exception:
            parts.append(f"{name}=-")
    return " ".join(parts)


def named_material() -> Dict[str, Any]:
    """What a real-data suite is pointed at when a record is made: the FDD_* variables (a digest of each value, so a book named in another place
    is another thing) and the databooks in the repo's root (name and size). A suite that skipped tests for want of them has a record that says
    nothing about what they would run (a review of fc289d7: only the names were kept, so the same variable naming another book read as unchanged)."""
    out: Dict[str, Any] = {k: hashlib.sha1(v.encode("utf-8", "replace")).hexdigest()[:10] for k, v in sorted(os.environ.items())
                           if k.startswith("FDD_") and k != "FDD_GATE_LOAD_CACHE"}
    out["__books__"] = sorted(f"{p.name}:{p.stat().st_size}" for p in ROOT.glob("*databook*.xlsx") if p.is_file())
    return out


def write_record(name: str, recorded: Dict[str, Any], map_dir: Path = MAP_DIR) -> Path:
    map_dir.mkdir(parents=True, exist_ok=True)
    payload = dict(recorded, suite=name, env=environment(), named=named_material())
    fd, tmp = tempfile.mkstemp(dir=str(map_dir), suffix=".tmp")
    with os.fdopen(fd, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=0, sort_keys=True)
    target = map_dir / f"{name}.json"
    os.replace(tmp, target)                                   # a reader never sees half a file
    return target


# ---------------------------------------------------------------------------------------------------------------- selection

def read_record(name: str, map_dir: Path = MAP_DIR) -> Optional[Dict[str, Any]]:
    try:
        return json.loads((map_dir / f"{name}.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def stale_reasons(name: str, root: Path = ROOT, map_dir: Path = MAP_DIR, limit: int = 4) -> List[str]:
    """Why a suite must run again: [] when nothing it ran has changed."""
    record = read_record(name, map_dir)
    if record is None:
        return ["no record"]
    reasons: List[str] = []
    if record.get("env") != environment():
        reasons.append("another interpreter or library version")
    if record.get("skipped") and record.get("named") != named_material():
        reasons.append("it skipped tests, and the material named to the gate (FDD_* variables, databooks in the root) is not what it was then")
    for rel, blocks in (record.get("functions") or {}).items():
        now = block_hashes(Path(root) / rel)
        for block, old in blocks.items():
            if now.get(block) != old:
                reasons.append(f"{rel}:{block}")
                if len(reasons) >= limit:
                    return reasons
    for rel, old in (record.get("files") or {}).items():
        if file_hash(Path(root) / rel) != old:
            reasons.append(rel)
            if len(reasons) >= limit:
                return reasons
    return reasons


def affected(names: Iterable[str], root: Path = ROOT, map_dir: Path = MAP_DIR) -> Dict[str, List[str]]:
    """{suite: reasons} for the suites that must run."""
    out = {}
    for name in names:
        why = stale_reasons(name, root, map_dir)
        if why:
            out[name] = why
    return out


def run_recorded(name: str, script: str, argv: List[str]) -> int:
    """Run a script of the repo in this process with the recorder on; a zero exit leaves a record under `name` (for the checks that are not
    unittest suites, such as baseline_snapshot.py)."""
    import runpy
    recorder = Recorder().start()
    sys.argv = [script] + list(argv)
    code = 0
    try:
        runpy.run_path(script, run_name="__main__")
    except SystemExit as stop:
        code = stop.code if isinstance(stop.code, int) else (0 if stop.code is None else 1)
    snapshot = recorder.stop()
    if code == 0:
        write_record(name, snapshot)
    return code


if __name__ == "__main__":
    # python impact_map.py run NAME SCRIPT [args...]
    if len(sys.argv) >= 4 and sys.argv[1] == "run":
        sys.exit(run_recorded(sys.argv[2], sys.argv[3], sys.argv[4:]))
    print(__doc__)
    sys.exit(2)
