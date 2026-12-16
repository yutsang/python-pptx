"""The "inc NAV&QoE" tick box in the left panel (2026-12-14).

    python ad-hoc/workbench/test_nav_qoe_toggle.py

Free, no model, no workbook. The box exists, is ticked by default (2026-12-16, the owner: if the UI takes a book, this runs too), keeps its value across reruns and across the reset of a processing session, and the
whole sidebar still renders with it there. Ticked, it brings nothing else with it: the two remark boxes ("facts the databook does not have") that were under it
were taken out on 2026-12-14 because the owner had no use for them, and a test says they stay out.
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
except Exception:                                                       # noqa: BLE001 -- no streamlit testing in this environment
    AppTest = None


def toggle_only():
    import streamlit as st
    from fdd_utils.ui.sidebar import render_nav_qoe_toggle
    with st.sidebar:
        st.session_state["seen"] = render_nav_qoe_toggle(st.session_state)


def whole_sidebar():
    import streamlit as st
    from fdd_utils.ui.sidebar import render_sidebar_upload
    render_sidebar_upload(st.session_state, lambda k: str(k))


def box(at):
    found = [c for c in at.sidebar.checkbox if c.key == "include_nav_qoe"]
    assert len(found) == 1, [c.key for c in at.sidebar.checkbox]
    return found[0]


@unittest.skipIf(AppTest is None, "streamlit.testing is not available")
class TheTickBox(unittest.TestCase):
    def test_it_is_there_with_the_name_the_team_asked_for_and_is_ticked(self):
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        self.assertFalse(at.exception)
        self.assertEqual(box(at).label, "inc NAV&QoE")
        self.assertTrue(box(at).value)
        self.assertIs(at.session_state["seen"], True)

    def test_ticked_it_brings_no_text_box_with_it(self):
        """The remark boxes under the tick (2026-12-14) were taken out on the owner's word: nothing but the tick is there, ticked or not."""
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        box(at).check().run()
        self.assertEqual([t.key for t in at.sidebar.text_area], [])

    def test_unticking_it_is_recorded_and_survives_the_next_rerun(self):
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        box(at).uncheck().run()
        self.assertIs(at.session_state["include_nav_qoe"], False)
        self.assertIs(at.session_state["seen"], False)
        at.run()
        self.assertFalse(box(at).value, "a rerun that touches nothing keeps a choice not to have the pages")

    def test_the_reset_of_a_processing_session_does_not_untick_it(self):
        from fdd_utils.ui.state import DEFAULT_SESSION_STATE, DELETE_SESSION_KEYS, RESET_SESSION_KEYS
        self.assertNotIn("include_nav_qoe", RESET_SESSION_KEYS)
        self.assertNotIn("include_nav_qoe", DELETE_SESSION_KEYS)
        self.assertNotIn("include_nav_qoe", DEFAULT_SESSION_STATE)

    def test_the_sidebar_as_a_whole_still_renders_with_it_and_without_a_file(self):
        at = AppTest.from_function(whole_sidebar, default_timeout=60).run()
        self.assertFalse(at.exception, [e.value for e in at.exception])
        self.assertTrue(box(at).value)
        names = [c.label for c in at.sidebar.checkbox]
        self.assertEqual(names.count("inc NAV&QoE"), 1, names)

    def test_only_the_run_the_page_starts_reads_it(self):
        """The box is read in one place: ui/agent_run.run_for_state hands it to the book it opens (what ticking does is test_nav_qoe_pages.py's). The sidebar
        only defines the key; nothing else looks at session_state["include_nav_qoe"], so a batch run or a script is never changed by a box nobody ticked."""
        import subprocess
        out = subprocess.run(["git", "grep", "-n", "include_nav_qoe", "--", "fdd_utils", "fdd_app.py"], capture_output=True, text=True, cwd=str(HERE.parents[1])).stdout
        readers = [line for line in out.splitlines() if "ui/sidebar.py" not in line and "ui/agent_run.py" not in line]
        self.assertEqual(readers, [], readers)


if __name__ == "__main__":
    unittest.main(verbosity=1)
