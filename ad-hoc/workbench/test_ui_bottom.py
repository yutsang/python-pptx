"""Closed boxes at the bottom of the review page, and Download at the right end of the bar of steps (2026-12-17, the owner).

    python ad-hoc/workbench/test_ui_bottom.py

Free, no model, no workbook. A closed box made anywhere on the page (in a column, in a step) is drawn last, in the order it was made, under everything else; a box that is open
stays where it is; a page that stops on a rerun leaves nothing queued for the next view; the bar has a Download that is greyed out until a deck was made and then offers the newest one.
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

try:
    from streamlit.testing.v1 import AppTest
except Exception:                                                       # noqa: BLE001 -- no streamlit testing in this environment
    AppTest = None


def page_with_boxes():
    import streamlit as st
    from fdd_utils.ui import bottom
    bottom.start(st.session_state)
    left, right = st.columns(2)
    with left:
        st.markdown("left one")
        bottom.expander("closed in a column", lambda: st.markdown("inside the first"))
    with right:
        st.markdown("right one")
    bottom.expander("open one stays", lambda: st.markdown("inside the open one"), expanded=True)
    for n in range(2):
        bottom.expander(f"made in a loop {n}", lambda n=n: st.markdown(f"inside loop {n}"))
    st.markdown("the last thing the page says")
    bottom.flush(st.session_state)


def view_on_its_own():
    import streamlit as st
    from fdd_utils.ui import bottom
    bottom.later(lambda: st.markdown("drawn at once, where it stands"))
    st.markdown("after it")


def bar(deck=""):
    import streamlit as st
    from fdd_utils.ui.review_flow import EXPORT_KEY, _bar_download
    if deck:
        st.session_state[EXPORT_KEY] = {"data": {"path": deck}}
    _bar_download(st.session_state)


def order(at):
    out = []
    for child in at.main.children.values():
        out.append((child.type, getattr(child, "label", None) or getattr(child, "value", None)))
    return out


@unittest.skipIf(AppTest is None, "streamlit testing is not available")
class TheBottom(unittest.TestCase):
    def test_a_closed_box_is_drawn_after_everything_else_in_the_order_it_was_made(self):
        at = AppTest.from_function(page_with_boxes, default_timeout=30).run()
        self.assertFalse(at.exception, at.exception)
        seen = order(at)
        last_line = next(i for i, (t, lbl) in enumerate(seen) if t == "markdown" and lbl == "the last thing the page says")
        after = seen[last_line + 1:]
        self.assertEqual(after, [("expander", "closed in a column"), ("expander", "made in a loop 0"), ("expander", "made in a loop 1")],
                         "every closed box comes after the page's last line, in the order they were made, though the first was made inside a column")

    def test_an_open_box_stays_where_it_was_made(self):
        at = AppTest.from_function(page_with_boxes, default_timeout=30).run()
        seen = order(at)
        last_line = next(i for i, (t, lbl) in enumerate(seen) if t == "markdown" and lbl == "the last thing the page says")
        self.assertIn(("expander", "open one stays"), seen[:last_line])
        self.assertNotIn("open one stays", [lbl for _, lbl in seen[last_line + 1:]])

    def test_a_box_made_in_a_loop_has_its_own_body(self):
        at = AppTest.from_function(page_with_boxes, default_timeout=30).run()
        inside = {e.label: [m.value for m in e.markdown] for e in at.expander}
        self.assertEqual(inside["made in a loop 0"], ["inside loop 0"])
        self.assertEqual(inside["made in a loop 1"], ["inside loop 1"])
        self.assertEqual(inside["closed in a column"], ["inside the first"])

    def test_a_view_used_on_its_own_draws_at_once(self):
        at = AppTest.from_function(view_on_its_own, default_timeout=30).run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([m.value for m in at.markdown], ["drawn at once, where it stands", "after it"])

    def test_a_flush_draws_each_box_once_and_leaves_the_queue_empty(self):
        at = AppTest.from_function(page_with_boxes, default_timeout=30).run()
        self.assertIsNone(at.session_state["_ws_bottom"])
        at.run()
        self.assertEqual(len(at.expander), 4, "a second run draws the same four, not eight")

    def test_the_download_in_the_bar_is_greyed_out_until_a_deck_was_made_and_then_offers_the_newest(self):
        none = AppTest.from_function(bar, default_timeout=30).run()
        self.assertFalse(none.exception, none.exception)
        found = none.get("download_button")
        self.assertEqual([(b.proto.label, b.proto.disabled) for b in found], [("Download", True)])
        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp) / "deck_ready.pptx"
            deck.write_bytes(b"PK-not-a-real-deck")
            made = AppTest.from_function(bar, kwargs={"deck": str(deck)}, default_timeout=30).run()
            self.assertFalse(made.exception, made.exception)
            self.assertEqual([(b.proto.label, b.proto.disabled) for b in made.get("download_button")], [("Download", False)])
            gone = AppTest.from_function(bar, kwargs={"deck": str(Path(tmp) / "missing.pptx")}, default_timeout=30).run()
            self.assertTrue(gone.get("download_button")[0].proto.disabled, "a deck whose file is gone is not offered")

    def test_review_flow_and_the_evidence_view_make_no_closed_box_where_they_stand(self):
        """A closed box is made through bottom.expander (or bottom.later): an `st.expander(` left in the review's own code would be drawn in the middle of the page again.
        Open ones (expanded=True or a state) are the exception and are named here."""
        import re
        root = HERE.parents[1] / "fdd_utils" / "ui"
        for name in ("review_flow.py", "evidence_view.py", "bridge_view.py"):
            text = (root / name).read_text(encoding="utf-8")
            found = [ln.strip() for ln in text.splitlines() if re.search(r"\bst\.expander\(", ln) and "bottom.py" not in ln]
            self.assertEqual(found, [], f"{name}: {found}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
