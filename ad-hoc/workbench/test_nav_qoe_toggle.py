"""The "inc NAV&QoE" tick box in the left panel (2026-12-14), and under it, once ticked, the two remark boxes of the pages.

    python ad-hoc/workbench/test_nav_qoe_toggle.py

Free, no model, no workbook. The box exists, is unticked by default, keeps its value across reruns and across the reset of a processing session, and the
whole sidebar still renders with it there. Ticked, there is a remark box for each page, and what is typed in it is in session_state["account_comments"] under
`__QoE__` / `__NAV__`, where the run the page starts reads the remarks of every account; unticked there is none and nothing is written there.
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


def toggle_with_remarks():
    import streamlit as st
    from fdd_utils.ui.sidebar import render_nav_qoe_toggle
    st.session_state.setdefault("account_comments", {})
    with st.sidebar:
        render_nav_qoe_toggle(st.session_state)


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
    def test_it_is_there_with_the_name_the_team_asked_for_and_is_unticked(self):
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        self.assertFalse(at.exception)
        self.assertEqual(box(at).label, "inc NAV&QoE")
        self.assertFalse(box(at).value)
        self.assertIs(at.session_state["seen"], False)

    def test_ticking_it_is_recorded_and_survives_the_next_rerun(self):
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        box(at).check().run()
        self.assertIs(at.session_state["include_nav_qoe"], True)
        self.assertIs(at.session_state["seen"], True)
        at.run()
        self.assertTrue(box(at).value, "a rerun that touches nothing keeps it")

    def test_the_reset_of_a_processing_session_does_not_untick_it(self):
        from fdd_utils.ui.state import DEFAULT_SESSION_STATE, DELETE_SESSION_KEYS, RESET_SESSION_KEYS
        self.assertNotIn("include_nav_qoe", RESET_SESSION_KEYS)
        self.assertNotIn("include_nav_qoe", DELETE_SESSION_KEYS)
        self.assertNotIn("include_nav_qoe", DEFAULT_SESSION_STATE)

    def test_the_sidebar_as_a_whole_still_renders_with_it_and_without_a_file(self):
        at = AppTest.from_function(whole_sidebar, default_timeout=60).run()
        self.assertFalse(at.exception, [e.value for e in at.exception])
        self.assertFalse(box(at).value)
        names = [c.label for c in at.sidebar.checkbox]
        self.assertEqual(names.count("inc NAV&QoE"), 1, names)

    def test_only_the_run_the_page_starts_reads_it(self):
        """The box is read in one place: ui/agent_run.run_for_state hands it to the book it opens (what ticking does is test_nav_qoe_pages.py's). The sidebar
        only defines the key; nothing else looks at session_state["include_nav_qoe"], so a batch run or a script is never changed by a box nobody ticked."""
        import subprocess
        out = subprocess.run(["git", "grep", "-n", "include_nav_qoe", "--", "fdd_utils", "fdd_app.py"], capture_output=True, text=True, cwd=str(HERE.parents[1])).stdout
        readers = [line for line in out.splitlines() if "ui/sidebar.py" not in line and "ui/agent_run.py" not in line]
        self.assertEqual(readers, [], readers)


@unittest.skipIf(AppTest is None, "streamlit.testing is not available")
class TheRemarkBoxes(unittest.TestCase):
    def areas(self, at):
        return {t.key: t for t in at.sidebar.text_area}

    def test_unticked_there_is_none_and_nothing_is_written_to_the_remarks(self):
        at = AppTest.from_function(toggle_with_remarks, default_timeout=30).run()
        self.assertEqual(self.areas(at), {})
        self.assertEqual(at.session_state["account_comments"], {})

    def test_ticked_there_is_one_for_each_page_and_what_is_typed_is_the_pages_remark(self):
        at = AppTest.from_function(toggle_with_remarks, default_timeout=30).run()
        box(at).check().run()
        areas = self.areas(at)
        self.assertEqual(sorted(areas), ["nav_qoe_remark_NAV", "nav_qoe_remark_QoE"])
        areas["nav_qoe_remark_QoE"].input("The impairment relates to a customer that went insolvent.").run()
        self.assertEqual(at.session_state["account_comments"]["__QoE__"], "The impairment relates to a customer that went insolvent.")
        self.assertEqual(at.session_state["account_comments"]["__NAV__"], "")
        at.run()
        self.assertEqual(self.areas(at)["nav_qoe_remark_QoE"].value, "The impairment relates to a customer that went insolvent.", "kept across a rerun")

    def test_a_page_with_no_remarks_dict_gets_no_box_and_no_error(self):
        at = AppTest.from_function(toggle_only, default_timeout=30).run()
        box(at).check().run()
        self.assertFalse(at.exception)
        self.assertEqual(self.areas(at), {})


if __name__ == "__main__":
    unittest.main(verbosity=1)
