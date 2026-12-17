"""Boxes drawn last (2026-12-17, the owner: "put all the collapsed boxes at the bottom of the page").

Streamlit draws an element where its call is made, and the closed boxes of the review (what is wrong with an account, the refs of the figures, the steps of the survey, the run's
activity) are made in the middle of columns and tabs. A box is therefore not drawn where its code stands: `expander` (or `later` for a call that draws more than a box) keeps
what is to be drawn, and `flush`, called once at the end of the page, draws every one of them in the order they were made, full width, under everything else.

The body of a box is a function, run once at the end of the same script run, so it sees the same state the page saw; a loop that makes several boxes binds its variable as a default
argument (`def draw(item=item)`), since the function runs after the loop is over.
"""
from __future__ import annotations

from typing import Any, Callable

import streamlit as st

KEY = "_ws_bottom"


def start(state: Any = None) -> None:
    """Forget what the last run kept: the page begins again, and a run that stopped on a rerun left its boxes unflushed."""
    (state if state is not None else st.session_state)[KEY] = []


def later(draw: Callable[[], None], state: Any = None) -> None:
    """Draw `draw()` at the end of the page. With no page started (a view used on its own) it is drawn at once, where it stands."""
    queue = (state if state is not None else st.session_state).get(KEY)
    if queue is None:
        draw()
    else:
        queue.append(draw)


def expander(label: str, draw: Callable[[], None], expanded: bool = False, state: Any = None) -> None:
    """A closed box with `draw()` inside it, at the end of the page. A box that is open (a binding in force, which is the step's own content) stays where it stands: only the
    collapsed ones were asked to go down."""
    if expanded:
        with st.expander(label, expanded=True):
            draw()
        return

    def box() -> None:
        with st.expander(label, expanded=False):
            draw()
    later(box, state)


def flush(state: Any = None) -> None:
    """Draw every box that was kept, once, in order. The queue is taken first, so a box that asks for another one does not make the page draw twice."""
    holder = state if state is not None else st.session_state
    queue, holder[KEY] = holder.get(KEY) or [], None
    for draw in queue:
        draw()
