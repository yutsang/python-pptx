"""Optional per-execution activity sink. Never records prompts, replies or cell values.
A Streamlit run and its findings worker have independent ContextVars. No sink
is retained in a saved/deep-copied WorkSession or invoked for another user.
"""
from contextlib import contextmanager
from contextvars import ContextVar

_sink = ContextVar('fdd_activity', default=None)


@contextmanager
def observing(callback):
    token = _sink.set(callback)
    try:
        yield
    finally:
        _sink.reset(token)


def emit(kind, text, **metadata):
    sink = _sink.get()
    if sink is not None:
        try:
            sink({'kind': kind, 'text': text, **metadata})
        except Exception:
            pass  # A disconnected UI must not replay or invalidate an actual provider call.
