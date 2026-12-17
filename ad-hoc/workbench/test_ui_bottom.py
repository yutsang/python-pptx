"""Closed boxes at the bottom of the review page, and Download at the right end of the bar of steps (2026-12-17, the owner).

    python ad-hoc/workbench/test_ui_bottom.py

Free, no model, no workbook. A closed box made anywhere on the page (in a column, in a step) is drawn last, in the order it was made, under everything else; a box that is open
stays where it is; a page that stops on a rerun leaves nothing queued for the next view; the bar has a Download that is greyed out until a deck was made and then offers the newest one.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

try:
    from streamlit.testing.v1 import AppTest
    from fdd_utils.ui.review_flow import one_click_download
    REAL_ONE_CLICK = one_click_download()               # what this Python's Streamlit can do (the 3.9 cell of CI has 1.50 at most): the page is asked what it does, not told
except Exception:                                                       # noqa: BLE001 -- no streamlit testing in this environment
    AppTest = None
    REAL_ONE_CLICK = False


def downloads(at):
    """Every control that says Download on the page, as (label, disabled): a live download_button, or the greyed-out button an older Streamlit gets."""
    return ([(b.proto.label, b.proto.disabled) for b in at.get("download_button")] + [(b.label, b.disabled) for b in at.button if b.label == "Download"])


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


def bar(version=""):
    """AppTest copies the body of a function and nothing around it, so the stub of a work (all the bar needs of one is the name of the entity, for the file's name) is made here."""
    import types
    import streamlit as st
    from fdd_utils.ui import review_flow as rf
    if version:
        st.__version__ = version                                         # the version this page runs on, said by the test (a Streamlit is not installed twice here)
    work = types.SimpleNamespace(source=types.SimpleNamespace(entity_name="Sample", workbook_path="Sample.xlsx", source_version="v1", candidates={}, language="Chn"))
    rf._bar_download(st.session_state, work)


def whole_bar(version=""):
    import types
    import streamlit as st
    from fdd_utils.ui import review_flow as rf
    if version:
        st.__version__ = version
    work = types.SimpleNamespace(source=types.SimpleNamespace(entity_name="Sample", workbook_path="Sample.xlsx", source_version="v1", candidates={}, language="Chn"))
    st.session_state.setdefault("ws_step", "3")
    rf._draw_bar(st.session_state, work)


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

    def test_the_bar_has_one_download_and_it_is_live_before_any_deck_was_made(self):
        """The owner, 2026-12-17: "only ONE Download at the right end of the bar; one click makes the deck from the latest accepted content and downloads it". The button is
        live from the start (it makes the deck), and it is the only one: no "Make + download", no "Make the deck"."""
        at = AppTest.from_function(bar, default_timeout=30).run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(downloads(at), [("Download", not REAL_ONE_CLICK)], "live where this Streamlit can make the file on the click, greyed out where it cannot")
        self.assertEqual([b.label for b in at.button if b.label != "Download"], [], "no other button is made by the bar")

    def test_the_bar_is_one_row_of_the_steps_then_one_download(self):
        """Download in the same row as Financials / Supporting / Comments, at the height of a tab (CSS, measured in Chrome: 32px, top and bottom equal)."""
        from fdd_utils.ui import review_flow as rf
        at = AppTest.from_function(whole_bar, default_timeout=30).run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(at.columns), 2, "the steps and Download are the two columns of one row")
        steps, download = at.columns
        self.assertEqual([c.type for c in steps.children.values()], ["radio"])
        labels = [b.proto.label for b in at.get("download_button")] + [b.label for b in at.button]
        self.assertEqual(labels, ["Download"], "no Make + download, no Make the deck, no second Download: " + repr(labels))
        self.assertEqual(len(download.get("download_button")) + len([b for b in download.children.values() if b.type == "button"]), 1, "and it is in the second column")
        self.assertIn("2rem", rf._BAR_CSS, "the button is as tall as a tab")
        self.assertIn("ws_bar_", rf._BAR_CSS)

    def test_a_streamlit_older_than_1_52_gets_a_greyed_out_download_that_says_what_to_install_and_no_second_button(self):
        """671dddc gave such a Streamlit a plain red button that made the deck, and Download beside it: two clicks, which the owner did not want. The version is the line
        (1.52.0 is the first whose download_button takes a function, read from the wheels 1.45 to 1.55)."""
        at = AppTest.from_function(bar, kwargs={"version": "1.51.1"}, default_timeout=30).run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([(b.label, b.disabled) for b in at.button], [("Download", True)])
        self.assertEqual(at.get("download_button"), [], "no download_button is made that this Streamlit would refuse")
        self.assertIn("streamlit>=1.52.0", at.button[0].help)
        if REAL_ONE_CLICK:                                                # a Streamlit that only claims 1.52 would be refused by the real call below
            again = AppTest.from_function(bar, kwargs={"version": "1.52.0"}, default_timeout=30).run()
            self.assertEqual([(b.proto.label, b.proto.disabled) for b in again.get("download_button")], [("Download", False)])

    def test_the_versions_that_can_and_cannot_hand_over_a_file_made_on_the_click(self):
        import streamlit as st
        from fdd_utils.ui import review_flow as rf
        before = st.__version__
        self.addCleanup(setattr, st, "__version__", before)
        for version, ok in [("1.28.0", False), ("1.49.1", False), ("1.51.2", False), ("1.52.0", True), ("1.52.0.dev0", True), ("1.66.1", True), ("2.0", True), ("garbage", False)]:
            st.__version__ = version
            self.assertEqual(rf.one_click_download(), ok, version)

    def test_requirements_ask_for_the_streamlit_that_the_one_click_needs(self):
        """The line the owner asked to be kept in step: the dependency and the install guide say the same minimum as the page."""
        import re
        from fdd_utils.ui import review_flow as rf
        root = HERE.parents[1]
        minimum = ".".join(map(str, rf.MIN_STREAMLIT_FOR_ONE_CLICK))
        text = (root / "requirements.txt").read_text(encoding="utf-8")
        line = next(l for l in text.splitlines() if l.strip().lower().startswith("streamlit") and 'python_version >= "3.10"' in l)
        self.assertEqual(re.search(r">=\s*([\d.]+)", line).group(1), minimum, line)
        self.assertIn(minimum, (root / "README.md").read_text(encoding="utf-8"), "the install guide names the same version")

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
