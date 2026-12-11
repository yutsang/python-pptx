"""A databook is read once per gate run and every test that asks for it gets its own copy (2026-12-11).

Why: `SourceSession.load` takes about seven seconds on the smallest book (the extraction deep-copies its rows), and the suites call it for nearly every
test: the gate was ten minutes of reading the same four workbooks again. A loaded session pickles in ten milliseconds, so the first process to ask reads
the workbook for real and leaves the session in a folder the gate made for this run; every other ask is a copy of that.

What stays real: the first load of each book in each run, the extraction suites (they call the extraction itself and hand it over), a load with an
`extraction=` or a `base_run=` (not cached), and baseline_snapshot.py (its own process, without the cache). What the cache must not change is which
suites a change selects: the functions and files the real load ran are kept with the entry and added to the recorder of every process that gets a
copy, so a suite that only reads a copy still lists the extraction code in its record (impact_map.py).

Only the gate switches it on (migration_checks.py sets FDD_GATE_LOAD_CACHE for its children); the app and a suite run by hand load as always.
"""
from __future__ import annotations

import hashlib
import json
import os
import pickle
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, Optional

ENV = "FDD_GATE_LOAD_CACHE"
_UNCACHED_ARGUMENTS = ("extraction", "base_run")           # a state handed over and used as it is (an empty one too); a run folder whose files are not hashed here
ROOT = Path(__file__).resolve().parents[2]
#: What a read depends on besides its arguments: the config of the machine and the account definitions. Another FDD_* variable in the environment is
#: another read as well (the run's own FDD_GATE_LOAD_CACHE is the one that is not). A review of 1e0f2ca reproduced a changed variable answered by the
#: copy of the read made under the old one.
_FILES_THE_READ_DEPENDS_ON = ("fdd_utils/config.yml", "fdd_utils/mappings.yml")
#: Suites that patch or count the extraction itself: they run without the cache (migration_checks._child_env), and `_extraction_is_patched` is the
#: second net for one that is not named here.
UNCACHED_SUITES = ("test_extraction_reuse", "test_variants_build")
#: What a read runs, by module: any function of these that is not the one that was there when the cache was installed means a test has patched the
#: extraction (a review of fc289d7 patched `fdd_utils.workbook.extract_balance_sheet_and_income_statement` and got the copy of the unpatched read).
#: A review of 59763de patched four more things a read depends on and got the copy of the unpatched read: a third-party reader
#: (`openpyxl.load_workbook`), a method of a class (`EvidenceContract.to_dict`), a function of the session module that is not under the prefixes above
#: (`fdd_utils.agent.session.find_financials_sheet`) and a module constant (`fdd_utils.keyword_registry.BS_END_KEYWORDS`). All four are watched now.
#: A review of 1f496ac found four more: a submodule of the workbook package imported only when the session first needs it (`fdd_utils.workbook.supporting`),
#: three modules `SourceSession.load` calls (`agent.layout`, `agent.tab_context`, `run_identity`), a constant changed in place (`patch.dict`, `list.append`),
#: and `__init__` of a watched class. The whole `fdd_utils.workbook` package is imported when the snapshot is taken, and a constant is kept with a digest of
#: what is in it.
_WATCHED_PREFIXES = ("fdd_utils.workbook", "fdd_utils.ai.facts", "fdd_utils.ai.evidence_contract", "fdd_utils.agent.session", "fdd_utils.keyword_registry",
                     "fdd_utils.agent.layout", "fdd_utils.agent.tab_context", "fdd_utils.run_identity")
_WATCHED_IMPORTS = ("fdd_utils.workbook", "fdd_utils.workbook.entity", "fdd_utils.ai.facts", "fdd_utils.ai.evidence_contract", "fdd_utils.agent.session",
                    "fdd_utils.keyword_registry", "fdd_utils.agent.layout", "fdd_utils.agent.tab_context", "fdd_utils.run_identity")
_WATCHED_THIRD_PARTY = (("openpyxl", "load_workbook"), ("pandas", "read_excel"))


def cache_key(args: tuple, kwargs: Dict[str, Any]) -> Optional[str]:
    """What a load depends on, as a short digest: the bytes of every workbook it is given and the rest of its arguments. None when it cannot be
    known (an argument that is not plain data, or one of the arguments that are never cached)."""
    if any(kwargs.get(name) is not None and kwargs.get(name) != "" for name in _UNCACHED_ARGUMENTS):
        return None
    parts = [f"env:{k}={v}" for k, v in sorted(os.environ.items()) if k.startswith("FDD_") and k != ENV]
    for rel in _FILES_THE_READ_DEPENDS_ON:
        path = ROOT / rel
        parts.append(f"{rel}=" + (hashlib.sha1(path.read_bytes()).hexdigest() if path.is_file() else "-"))
    for name, value in [(f"#{i}", v) for i, v in enumerate(args)] + [(k, kwargs[k]) for k in sorted(kwargs) if kwargs[k] is not None]:
        if isinstance(value, (str, os.PathLike)) and os.path.isfile(value):
            # The path is part of the key as well as the bytes: a session records the path it was read from, and a copy that names another suite's
            # temporary file (deleted by now) failed the app flows' export only when the suites ran side by side (2026-12-11).
            parts.append(f"{name}=file:{os.path.realpath(value)}:" + hashlib.sha1(Path(value).read_bytes()).hexdigest())
        elif value is None or isinstance(value, (str, int, float, bool)):
            parts.append(f"{name}={value!r}")
        elif isinstance(value, dict):
            try:
                parts.append(f"{name}=" + json.dumps(value, sort_keys=True))
            except (TypeError, ValueError):
                return None
        else:
            return None
    return hashlib.sha1("\n".join(parts).encode("utf-8")).hexdigest()[:20]


def install(cache_dir: str) -> None:
    """Replace SourceSession.load in this process by one that reads from, and fills, `cache_dir`."""
    from fdd_utils.agent.session import SourceSession
    real = SourceSession.__dict__["load"].__func__
    folder = Path(cache_dir)
    memory: Dict[str, Dict[str, Any]] = {}
    originals = _the_extraction_as_it_is()

    def load(cls, *args, **kwargs):
        key = cache_key(args, kwargs) if cls is SourceSession and not _extraction_is_patched(originals) else None
        if key is None:
            return real(cls, *args, **kwargs)
        entry = memory.get(key)
        path = folder / f"{key}.pkl"
        if entry is None and path.exists():
            try:
                entry = pickle.loads(path.read_bytes())
            except Exception:                                          # noqa: BLE001 -- a half-written or damaged entry is a miss
                entry = None
        if entry is not None:
            memory[key] = entry
            _tell_the_recorders(entry)
            return pickle.loads(entry["session"])
        recorder = _start_recorder()
        try:
            session = real(cls, *args, **kwargs)
        finally:
            codes, files = _stop_recorder(recorder)
        try:
            entry = {"session": pickle.dumps(session), "codes": codes, "files": files}
        except Exception:                                              # noqa: BLE001 -- a session that cannot be copied is simply not cached
            return session
        memory[key] = entry
        try:
            fd, tmp = tempfile.mkstemp(dir=str(folder), suffix=".tmp")
            with os.fdopen(fd, "wb") as handle:
                pickle.dump(entry, handle)
            os.replace(tmp, path)                                      # a reader never sees half a file
        except OSError:                                                # Windows: another process had the entry open; it wrote the same one
            try:
                os.unlink(tmp)
            except (OSError, UnboundLocalError):
                pass
        return session

    SourceSession.load = classmethod(load)


def _is_constant_name(attribute: str) -> bool:
    # A dict named _CACHE is filled by the read itself (`visibility._CACHE`, `facts._CACHE`): watching its content as a constant made every process that had
    # read one book see the next test as "patched" and read for real (gate wall 329 s -> 564 s, 2026-12-11, measured by `CHANGED BY A REAL LOAD`).
    # A cache is not an input of the read, so only its identity is watched (a test that replaces the dict still counts). Known limit, left as it is
    # (a review of e41892f): a test that writes into such a dict in place (patch.dict) is not seen; no suite does, and a read cannot tell that from its own fill.
    return attribute.upper() == attribute and any(ch.isalpha() for ch in attribute)


def _is_filled_by_the_read(attribute: str) -> bool:
    return "CACHE" in attribute.upper()


def _digest(value: Any) -> Optional[str]:
    """What a list, dict or set holds, as a short digest, so that a constant changed in place is seen; None for anything else."""
    if isinstance(value, (list, dict, set, tuple, frozenset)):
        try:
            return hashlib.sha1(repr(sorted(value, key=repr) if isinstance(value, (set, frozenset)) else value).encode("utf-8", "replace")).hexdigest()[:12]
        except Exception:                                              # noqa: BLE001
            return None
    return None


def _the_extraction_as_it_is() -> Dict[tuple, Any]:
    """What the read runs as it is now, to be compared with later: {(module, name): (the function or constant, a digest of a container's content),
    (module, class, name): (a member of a class defined in the module, None)}."""
    import importlib
    import pkgutil
    for module_name in _WATCHED_IMPORTS:
        try:
            module = importlib.import_module(module_name)
        except Exception:                                              # noqa: BLE001 -- a module that does not import has nothing to patch
            continue
        if module_name == "fdd_utils.workbook":
            for info in pkgutil.walk_packages(getattr(module, "__path__", []), module_name + "."):
                try:
                    importlib.import_module(info.name)                 # a submodule imported lazily is still part of the read
                except Exception:                                      # noqa: BLE001
                    continue
    out: Dict[tuple, Any] = {}
    for module_name, module in list(sys.modules.items()):
        if module is None or not module_name.startswith(_WATCHED_PREFIXES):
            continue
        for attribute, value in list(vars(module).items()):
            if attribute.startswith("__"):
                continue
            if isinstance(value, type):
                if getattr(value, "__module__", None) == module_name:
                    for member, held in list(vars(value).items()):
                        # `SourceSession.load` is the one this cache replaces: every later look would see it as patched and the cache would never answer (the first
                        # run of this watch took the gate from 153 s to 964 s). Everything else of the class is the read.
                        if module_name == "fdd_utils.agent.session" and attribute == "SourceSession" and member == "load":
                            continue
                        if (not member.startswith("__") or member in ("__init__", "__new__")) and (callable(held) or isinstance(held, (staticmethod, classmethod, property))):
                            out[(module_name, attribute, member)] = (held, None)
            elif callable(value) or _is_constant_name(attribute):
                out[(module_name, attribute)] = (value, None if _is_filled_by_the_read(attribute) else _digest(value))
    for module_name, attribute in _WATCHED_THIRD_PARTY:
        module = sys.modules.get(module_name)
        if module is not None and hasattr(module, attribute):
            out[(module_name, attribute)] = (getattr(module, attribute), None)
    return out


def _extraction_is_patched(originals: Dict[tuple, Any]) -> bool:
    """True while a test has replaced a function, a method or a constant the read runs with a mock, or changed a container in place: a copy would answer
    it without running it."""
    for key, (original, digest) in originals.items():
        module = sys.modules.get(key[0])
        if module is None:
            continue
        if len(key) == 3:
            holder = getattr(module, key[1], None)
            if isinstance(holder, type) and vars(holder).get(key[2], original) is not original:
                return True
        else:
            now = getattr(module, key[1], original)
            if now is not original or (digest is not None and _digest(now) != digest):
                return True
    return False


def _start_recorder():
    if not hasattr(sys, "monitoring"):
        return None
    try:
        import impact_map
        return impact_map.Recorder().start()
    except Exception:                                                  # noqa: BLE001 -- no free tool id: the copy then records less, never more
        return None


def _stop_recorder(recorder):
    if recorder is None:
        return [], []
    recorder.stop()
    return sorted(recorder.codes), sorted(recorder.files)


def _tell_the_recorders(entry: Dict[str, Any]) -> None:
    """A copy is what the real load would have given: the code and files that load ran count as run by whoever got the copy."""
    try:
        import impact_map
    except ImportError:
        return
    for recorder in list(impact_map._active):
        recorder.codes.update((name, qualname) for name, qualname in entry["codes"])
        recorder.files.update(entry["files"])


def from_environment() -> bool:
    folder = os.environ.get(ENV)
    if not folder:
        return False
    install(folder)
    return True
