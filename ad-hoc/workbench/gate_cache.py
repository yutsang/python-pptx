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
_UNCACHED_ARGUMENTS = ("extraction", "base_run")           # a state handed over and used as it is; a run folder whose files are not hashed here


def cache_key(args: tuple, kwargs: Dict[str, Any]) -> Optional[str]:
    """What a load depends on, as a short digest: the bytes of every workbook it is given and the rest of its arguments. None when it cannot be
    known (an argument that is not plain data, or one of the arguments that are never cached)."""
    if any(kwargs.get(name) not in (None, "", {}) for name in _UNCACHED_ARGUMENTS):
        return None
    parts = []
    for name, value in [(f"#{i}", v) for i, v in enumerate(args)] + [(k, kwargs[k]) for k in sorted(kwargs) if kwargs[k] is not None]:
        if isinstance(value, (str, os.PathLike)) and os.path.isfile(value):
            parts.append(f"{name}=file:" + hashlib.sha1(Path(value).read_bytes()).hexdigest())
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

    def load(cls, *args, **kwargs):
        key = cache_key(args, kwargs) if cls is SourceSession else None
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
        fd, tmp = tempfile.mkstemp(dir=str(folder), suffix=".tmp")
        with os.fdopen(fd, "wb") as handle:
            pickle.dump(entry, handle)
        os.replace(tmp, path)                                          # a reader never sees half a file
        return session

    SourceSession.load = classmethod(load)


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
