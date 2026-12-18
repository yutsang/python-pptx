"""A Windows console must not be able to freeze the app (2026-12-18).

What happened: a run's export that takes about 2 s took 1014 s on the company machine, and the log had no line for the 17 minutes between "Starting export" and the
next step. The app thread was blocked inside a write to the console. A classic console window (cmd.exe in conhost) has QuickEdit mode on by default: one click, or a
drag over the text, starts a selection, and while a selection is open the console holds back every write of the process until a key is pressed. The owner's own
description of it was "cmd stops, press space and Streamlit shows".

What this does: at start-up, on Windows only, it switches QuickEdit off for the console's input, so a click can no longer open a selection and nothing is held back.
The mode is put back when the process exits, so the window is the way it was for the next command.

What it costs: with QuickEdit off the mouse no longer selects text in that window. To copy console text, open the window menu (the icon top left) -> Edit -> Mark,
or set FDD_KEEP_QUICKEDIT=1 to leave the console alone.

Rejected: a thread that sends a key press every 5 to 10 seconds. It cannot be tried off Windows, an injected key lands in the input of the next cmd command, and
Esc or Enter would also cancel or copy a selection the person is making on purpose. Switching the cause off does the same without touching the keyboard.

Rejected: a queue between the log and the console, so that a paused console only stops a helper thread. The log is what the owner pastes back, and a bounded queue
drops lines while a full one grows without limit. print() and the other libraries write to the console directly and would not have gone through it.
"""
from __future__ import annotations

import atexit
import ctypes
import os
from typing import Any, Callable, Mapping, Optional, Tuple

STD_INPUT_HANDLE = -10
ENABLE_QUICK_EDIT_MODE = 0x0040
ENABLE_EXTENDED_FLAGS = 0x0080          # the QuickEdit bit is only read when this one is set too
KEEP_ENV = "FDD_KEEP_QUICKEDIT"

_done: Optional[str] = None


def _kernel32() -> Any:
    """The real kernel32 with the argument types Windows needs; only called on Windows."""
    from ctypes import wintypes
    k = ctypes.WinDLL("kernel32", use_last_error=True)      # type: ignore[attr-defined]
    k.GetStdHandle.argtypes = [wintypes.DWORD]
    k.GetStdHandle.restype = wintypes.HANDLE
    k.GetConsoleMode.argtypes = [wintypes.HANDLE, ctypes.POINTER(ctypes.c_uint32)]
    k.GetConsoleMode.restype = wintypes.BOOL
    k.SetConsoleMode.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    k.SetConsoleMode.restype = wintypes.BOOL
    return k


def apply(kernel32: Any, environ: Mapping[str, str], os_name: str) -> Tuple[str, Optional[Callable[[], None]]]:
    """Switch QuickEdit off. Returns what was done and a function that puts the mode back (None when nothing was changed)."""
    if os_name != "nt":
        return "not a Windows console", None
    if str(environ.get(KEEP_ENV, "")).strip().lower() in ("1", "true", "yes", "on"):
        return "console left as it was (%s is set)" % KEEP_ENV, None
    try:
        handle = kernel32.GetStdHandle(STD_INPUT_HANDLE)
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return "input is not a console (redirected or no window), nothing to change", None
        before = int(mode.value)
        if not before & ENABLE_QUICK_EDIT_MODE:
            return "console QuickEdit already off", None
        after = (before & ~ENABLE_QUICK_EDIT_MODE) | ENABLE_EXTENDED_FLAGS
        if not kernel32.SetConsoleMode(handle, after):
            return "console QuickEdit could not be switched off (SetConsoleMode refused)", None

        def restore() -> None:
            try:
                kernel32.SetConsoleMode(handle, before)
            except Exception:
                pass
        return "console QuickEdit switched off, a click in the window no longer pauses the app", restore
    except Exception as exc:        # the guard must never be the reason the app does not start
        return "console QuickEdit not changed (%s: %s)" % (type(exc).__name__, exc), None


def keep_console_running() -> str:
    """Once per process (Streamlit runs the page script again on every click, this module is imported once). Returns the line the app logs."""
    global _done
    if _done is not None:
        return _done
    if os.name != "nt":
        _done = "not a Windows console"
        return _done
    try:
        kernel32 = _kernel32()
    except Exception as exc:
        _done = "console QuickEdit not changed (%s: %s)" % (type(exc).__name__, exc)
        return _done
    _done, restore = apply(kernel32, os.environ, os.name)
    if restore is not None:
        atexit.register(restore)
    return _done
