"""agent.overview_fit: the executive summary is written to the size the template's band holds (2026-12-13). Free, scripted models, a synthetic template.

    python ad-hoc/workbench/test_summary_budget.py

The writer of the summary was asked for a fixed 140 characters while the exporter measured a band that holds 300. This holds: the measurement taken out of the
generator gives the numbers it gave; the English unit is turned back the way overview_prompt reads it; a band that cannot be measured is 140 as before;
the flag off changes nothing; an overview written at one size is stale when the band holds another; and the size survives a save.

GOLDEN below was recorded from the generator's own method BEFORE the measurement was taken out of it (six synthetic bands, both languages): a refactor that
changes one of them is not the refactor this claims to be.
"""
from __future__ import annotations

import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

from fdd_utils.agent import controller as C  # noqa: E402
from fdd_utils.agent import export as EX  # noqa: E402
from fdd_utils.agent import overview as O  # noqa: E402
from fdd_utils.agent import overview_fit as OF  # noqa: E402
from fdd_utils.agent import routing as R  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from fdd_utils.pptx.gen_summary import _SummaryMixin, summary_length_targets  # noqa: E402
from test_agent_workflow import GOOD, Writer, amount_claim, writer_view  # noqa: E402
from test_workspace import ACCOUNT, P2, session_on, write_book  # noqa: E402

SETTINGS = {"executive_summary": {"target_chars_chi": 144, "target_words_eng": 110, "target_lines": 4}, "commentary_packing": {}}


def band(width_in, height_in, below_top_in=None, shape=True):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if shape:
        slide.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(width_in), Inches(height_in)).name = "coSummaryShape"
    if below_top_in is not None:
        slide.shapes.add_textbox(Inches(0.5), Inches(below_top_in), Inches(width_in), Inches(1.0)).name = "table"
    return prs


BANDS = {
    "wide_with_gap": lambda: band(9.0, 0.9, 3.2), "wide_no_gap": lambda: band(9.0, 0.9), "tall": lambda: band(9.0, 2.2, 4.5),
    "narrow": lambda: band(4.0, 1.2, 3.0), "too_short_box": lambda: band(9.0, 0.12), "no_shape": lambda: band(9.0, 0.9, 3.2, shape=False),
}
#: (chi, eng) of _summary_length_targets for each band, recorded before the measurement left the generator; MEASURED: both width and lines came from the shape
GOLDEN = {
    "wide_with_gap": {"chi": (757, 110), "eng": (144, 319), "measured": True},
    "wide_no_gap": {"chi": (294, 110), "eng": (144, 124), "measured": True},
    "tall": {"chi": (1235, 110), "eng": (144, 521), "measured": True},
    "narrow": {"chi": (341, 110), "eng": (144, 108), "measured": True},
    "too_short_box": {"chi": (220, 110), "eng": (144, 110), "measured": False},       # under one line: the lines are guessed, so nothing is measured
    "no_shape": {"chi": (144, 110), "eng": (144, 110), "measured": False},
}


class Stub(_SummaryMixin):
    """The generator's side of it: what the mixin reads from `self`."""

    def __init__(self, prs):
        self.presentation, self.pptx_settings = prs, SETTINGS

    def _packing_settings(self, statement_type=None):
        return dict(self.pptx_settings.get("commentary_packing") or {})


class MeasurementTakenOutOfTheGenerator(unittest.TestCase):
    def test_the_generator_and_the_function_give_the_numbers_the_generator_gave(self):
        for name, make in BANDS.items():
            for language, chinese in (("chi", True), ("eng", False)):
                with self.subTest(name, language=language):
                    want = GOLDEN[name][language]
                    self.assertEqual(Stub(make())._summary_length_targets(chinese), want, "the generator's method")
                    self.assertEqual(summary_length_targets(make(), chinese, SETTINGS["executive_summary"], SETTINGS["commentary_packing"]), want, "the function")

    def test_measured_is_true_only_when_the_width_and_the_lines_came_from_the_shape(self):
        for name, make in BANDS.items():
            info = {}
            summary_length_targets(make(), True, SETTINGS["executive_summary"], {}, info)
            with self.subTest(name):
                self.assertEqual(info["measured"], GOLDEN[name]["measured"], info)
                if info["measured"]:
                    self.assertGreaterEqual(info["lines"], 1)
                    self.assertGreater(info["chars_per_line"], 1)

    def test_no_info_asked_changes_nothing_and_raises_nothing(self):
        self.assertEqual(summary_length_targets(band(9.0, 0.9), True, SETTINGS["executive_summary"], {}),
                         summary_length_targets(band(9.0, 0.9), True, SETTINGS["executive_summary"], {}, {}))
        self.assertEqual(summary_length_targets(None, True, None, None), (144, 110), "nothing to measure: the shipped numbers")


class Units(unittest.TestCase):
    def test_the_english_target_in_words_comes_back_as_the_words_the_prompt_asks_for(self):
        for words in range(1, 700):
            chars = OF.chars_for_words(words)
            self.assertEqual(chars * 3 // 4, words, (words, chars))
        for words in (45, 124, 319):
            prompt = O.overview_prompt("BS", "Eng", OF.chars_for_words(words))
            self.assertIn(f"at most {words} words", prompt)

    def test_the_chinese_target_is_passed_as_it_is(self):
        self.assertIn("at most 294 Chinese characters", O.overview_prompt("BS", "Chi", 294))


class TheBandOfATemplate(unittest.TestCase):
    def setUp(self):
        OF._CACHE.clear()
        self.tmp = tempfile.mkdtemp(prefix="band_")
        self.addCleanup(OF._CACHE.clear)
        self.settings = mock.patch("fdd_utils.pptx.payloads._load_pptx_settings", return_value=SETTINGS)
        self.settings.start()
        self.addCleanup(self.settings.stop)

    def template(self, name, prs):
        path = os.path.join(self.tmp, name + ".pptx")
        prs.save(path)
        return path

    def test_a_band_that_can_be_measured_gives_the_exporters_number_in_the_units_write_overview_takes(self):
        path = self.template("ok", band(9.0, 0.9))
        zh, en = OF.band("Chi", path), OF.band("Eng", path)
        self.assertEqual((zh["chars"], zh["target"], zh["unit"]), (294, 294, "chars"))
        self.assertEqual((en["target"], en["unit"], en["chars"]), (124, "words", OF.chars_for_words(124)))
        self.assertEqual(en["chars"] * 3 // 4, 124)
        self.assertGreaterEqual(zh["lines"], 1)

    def test_a_chinese_language_code_of_either_spelling_is_chinese(self):
        path = self.template("ok", band(9.0, 0.9))
        self.assertEqual(OF.band("Chn", path)["chars"], OF.band("Chi", path)["chars"])

    def test_where_the_band_cannot_be_measured_there_is_no_answer_and_the_caller_keeps_140(self):
        self.assertIsNone(OF.band("Chi", os.path.join(self.tmp, "no_such_template.pptx")), "no template")
        self.assertIsNone(OF.band("Chi", self.template("noshape", band(9.0, 0.9, shape=False))), "no coSummaryShape")
        self.assertIsNone(OF.band("Chi", self.template("short", band(9.0, 0.12))), "a band under one line: its lines are a guess")
        garbage = os.path.join(self.tmp, "garbage.pptx")
        Path(garbage).write_bytes(b"not a presentation")
        self.assertIsNone(OF.band("Chi", garbage), "a file python-pptx cannot open")

    def test_a_measurement_that_went_wrong_is_not_a_band(self):
        path = self.template("ok", band(9.0, 0.9))
        with mock.patch("fdd_utils.pptx.gen_summary.summary_length_targets", side_effect=lambda *a, **k: (a[4].update(measured=True, lines=4.0, chars_per_line=1.0) or (10, 5))):
            self.assertIsNone(OF.band("Chi", path), f"under {OF.MIN_CHARS} characters")

    def test_the_answer_is_kept_by_template_and_asked_again_when_the_template_changes(self):
        path = self.template("ok", band(9.0, 0.9))
        real = summary_length_targets
        with mock.patch("fdd_utils.pptx.gen_summary.summary_length_targets", side_effect=real) as spy:
            OF.band("Chi", path)
            OF.band("Chi", path)
            self.assertEqual(spy.call_count, 1, "the page asks on every render of an overview")
            os.utime(path, ns=(10**18, 10**18))
            OF.band("Chi", path)
            self.assertEqual(spy.call_count, 2, "another modification time is another template")
            OF.band("Eng", path)
            self.assertEqual(spy.call_count, 3, "another language is another measurement")


class TheCacheOfBands(unittest.TestCase):
    """A review of ee0903e (2026-12-14): the cache handed out its own dict, and kept a template that could not be opened for as long as the file did not change."""

    def setUp(self):
        OF._CACHE.clear()
        self.addCleanup(OF._CACHE.clear)
        self.tmp = tempfile.mkdtemp(prefix="cache_")
        self.path = os.path.join(self.tmp, "t.pptx")
        band(9.0, 0.9).save(self.path)
        patcher = mock.patch("fdd_utils.pptx.payloads._load_pptx_settings", return_value=SETTINGS)
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_a_caller_that_changes_the_answer_does_not_change_the_next_one(self):
        first = OF.band("Chi", self.path)
        first["chars"] = 1
        first.clear()
        self.assertEqual(OF.band("Chi", self.path)["chars"], 294)

    def test_a_template_that_could_not_be_opened_is_asked_again_not_remembered_as_unmeasurable(self):
        with mock.patch("pptx.Presentation", side_effect=PermissionError("sharing violation")):
            self.assertIsNone(OF.band("Chi", self.path))
        self.assertEqual(OF.band("Chi", self.path)["chars"], 294, "the file could be read the next time")

    def test_a_template_that_has_no_band_is_remembered_as_that(self):
        noshape = os.path.join(self.tmp, "noshape.pptx")
        band(9.0, 0.9, shape=False).save(noshape)
        self.assertIsNone(OF.band("Chi", noshape))
        with mock.patch("pptx.Presentation", side_effect=AssertionError("asked again")):
            self.assertIsNone(OF.band("Chi", noshape))


class WriteOverview(unittest.TestCase):
    """WorkSession.write_overview with the flag off, on, on and unmeasurable, and with a size given."""

    def work(self, config):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})

        def strong(system, user, n):
            import json
            ref = json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])["balance"]["ref"]
            return {"claims": [{"account": ACCOUNT, "kind": "amount", "text": "应收账款余额130.0万元", "periods": [P2], "cites": [ref]}]}
        self.strong = Writer(strong)
        book = os.path.join(tempfile.mkdtemp(prefix="fit_"), "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        work = W.WorkSession(source, model=cheap, escalation=self.strong, model_name="m", policy=R.Policy(mode="escalate"),
                             budget=C.Budget(max_steps=8), prepare=True, config=config)
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        return work

    def asked(self):
        return int(re.search(r"at most (\d+) Chinese characters", self.strong.systems[-1]).group(1))

    def test_with_the_flag_off_the_size_is_140_and_nothing_is_recorded(self):
        work = self.work({"agent": {}})
        with mock.patch("fdd_utils.agent.overview_fit.band", side_effect=AssertionError("asked while the flag is off")):
            work.write_overview("escalation", [ACCOUNT])
        self.assertEqual(self.asked(), 140)
        self.assertIsNone(work.source.overview_chars)
        self.assertNotIn("fit", [e for e in work.events if e.get("type") == "overview"][-1])

    def test_with_the_flag_on_the_writer_is_asked_for_the_size_the_band_holds_and_it_is_recorded(self):
        work = self.work({"agent": {"overview_fit": True}})
        fit = {"chars": 300, "target": 300, "unit": "chars", "lines": 4.35, "chars_per_line": 75.0}
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value=fit) as measured:
            work.write_overview("escalation", [ACCOUNT])
        self.assertEqual(self.asked(), 300)
        self.assertEqual(work.source.overview_chars, 300)
        self.assertEqual([e for e in work.events if e.get("type") == "overview"][-1]["fit"], fit)
        self.assertEqual(measured.call_args.args[0], work.source.language)

    def test_with_the_flag_on_and_a_band_that_cannot_be_measured_it_is_140_as_before(self):
        work = self.work({"agent": {"overview_fit": True}})
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value=None):
            work.write_overview("escalation", [ACCOUNT])
        self.assertEqual(self.asked(), 140)
        self.assertIsNone(work.source.overview_chars)

    def test_a_size_that_is_passed_in_is_used_as_it_is_whatever_the_flag_says(self):
        work = self.work({"agent": {"overview_fit": True}})
        with mock.patch("fdd_utils.agent.overview_fit.band", side_effect=AssertionError("asked although a size was given")):
            work.write_overview("escalation", [ACCOUNT], chars=60)
        self.assertEqual(self.asked(), 60)
        self.assertIsNone(work.source.overview_chars)

    def test_a_rewrite_without_a_measurement_forgets_the_size_of_the_one_before(self):
        work = self.work({"agent": {"overview_fit": True}})
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value={"chars": 300, "target": 300, "unit": "chars", "lines": 4.0, "chars_per_line": 75.0}):
            work.write_overview("escalation", [ACCOUNT])
        self.assertEqual(work.source.overview_chars, 300)
        work.write_overview("escalation", [ACCOUNT], chars=60)
        self.assertIsNone(work.source.overview_chars)


class Freshness(unittest.TestCase):
    """An overview written to one size is stale when the band holds another; one written without the flag is never made stale by it."""

    def written_at(self, chars):
        helper = WriteOverview()
        work = helper.work({"agent": {"overview_fit": True}})
        fit = {"chars": chars, "target": chars, "unit": "chars", "lines": 4.0, "chars_per_line": 75.0} if chars else None
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value=fit):
            work.write_overview("escalation", [ACCOUNT])
        return work

    def state(self, work, *, flag, now):
        with mock.patch("fdd_utils.agent.flag.overview_fit", return_value=flag), \
                mock.patch("fdd_utils.agent.overview_fit.band", return_value=({"chars": now} if now else None)):
            return EX.overview_state(work.source)

    def test_the_overview_is_current_while_the_band_holds_the_size_it_was_written_to(self):
        work = self.written_at(300)
        self.assertEqual(self.state(work, flag=True, now=300), "current")

    def test_a_band_that_holds_another_size_now_makes_it_stale(self):
        work = self.written_at(300)
        self.assertEqual(self.state(work, flag=True, now=200), "stale")

    def test_a_band_that_cannot_be_measured_now_is_not_a_reason_to_throw_the_overview_away(self):
        work = self.written_at(300)
        self.assertEqual(self.state(work, flag=True, now=None), "current")

    def test_with_the_flag_off_the_recorded_size_is_not_looked_at(self):
        work = self.written_at(300)
        self.assertEqual(self.state(work, flag=False, now=200), "current")

    def test_an_overview_written_without_a_measurement_is_never_made_stale_by_one(self):
        work = self.written_at(0)
        self.assertIsNone(work.source.overview_chars)
        self.assertEqual(self.state(work, flag=True, now=200), "current")

    def test_the_size_survives_a_save_and_a_reload_and_nothing_recorded_nothing_saved(self):
        work = self.written_at(300)
        data = work.to_dict()
        self.assertEqual(data["overview_chars"], 300)
        work.source.overview_chars = None
        work._restore(data)
        self.assertEqual(work.source.overview_chars, 300)
        work.source.overview_chars = None
        self.assertNotIn("overview_chars", work.to_dict(), "nothing recorded, nothing saved: a session without the flag is saved as it was")

    def test_the_flag_is_read_from_the_config_the_session_was_run_with_not_from_config_yml(self):
        """A review of ee0903e: the check read config.yml, so a trial that ran with its own config and a config.yml that said otherwise disagreed."""
        work = self.written_at(300)
        self.assertIs(work.source.workspace, work)
        def config(given):
            if given is None:
                raise AssertionError("config.yml was read")
            return given
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value={"chars": 200}), mock.patch("fdd_utils.agent.flag._config", side_effect=config):
            work.config = {"agent": {"overview_fit": True}}
            self.assertEqual(EX.overview_state(work.source), "stale")
            work.config = {"agent": {"overview_fit": False}}
            self.assertEqual(EX.overview_state(work.source), "current", "the session's own config says off")

    def test_a_new_reading_of_the_workbook_forgets_the_size(self):
        work = self.written_at(300)
        self.assertEqual(work.source.overview_chars, 300)
        from fdd_utils.agent.session import SourceSession
        fresh = session_on(work.source.load_params["workbook"])
        fresh.load_params = dict(work.source.load_params)
        with mock.patch.object(SourceSession, "load", classmethod(lambda cls, **_k: fresh)):
            work.source.refresh()
        self.assertIsNone(work.source.overview_chars)
        self.assertEqual(work.source.overview, {}, "what was written from the old reading goes with it")

    def test_the_delivery_says_which_of_the_two_made_the_summary_stale(self):
        from fdd_utils.agent.export import session_delivery
        work = self.written_at(300)

        def why():
            findings = session_delivery(work.source, {}, first_generation=True)[0] if isinstance(session_delivery(work.source, {}, first_generation=True), tuple) \
                else session_delivery(work.source, {}, first_generation=True)
            return " ".join(str(getattr(f, "message", f)) for f in getattr(findings, "findings", findings))
        with mock.patch("fdd_utils.agent.overview_fit.band", return_value={"chars": 200}):
            text = why()
        self.assertIn("another size than the template's holds now", text)
        self.assertNotIn("after an edit", text)

    def test_the_flag_exists_and_is_off_by_default_in_both_configs(self):
        import yaml
        from fdd_utils.agent import flag as F
        self.assertFalse(F.overview_fit({}))
        self.assertTrue(F.overview_fit({"agent": {"overview_fit": True}}))
        example = HERE.parents[1] / "fdd_utils" / "config.example.yml"
        self.assertIs(yaml.safe_load(example.read_text(encoding="utf-8"))["agent"]["overview_fit"], False)



class TooShortIsJudgedAgainstTheSizeAsked(unittest.TestCase):
    """overview.too_short takes the size asked for, but its only caller (export.short_overview_sections) never passed it: with the flag on, 80 characters
    written for a band that holds 300 were measured against 140 and kept, so the splice the floor exists for never came."""

    def sections(self, language, overview, chars):
        from types import SimpleNamespace
        from fdd_utils.agent.export import short_overview_sections
        return short_overview_sections(SimpleNamespace(language=language, overview=overview, overview_chars=chars))

    def test_a_summary_under_half_of_the_recorded_size_is_left_to_the_splice(self):
        self.assertEqual(self.sections("Chi", {"BS": "甲" * 100}, 300), ["BS"], "100 < 150")
        self.assertEqual(self.sections("Chi", {"BS": "甲" * 150}, 300), [], "the floor is half, and half is kept")

    def test_without_a_recorded_size_the_floor_is_the_old_one(self):
        self.assertEqual(self.sections("Chi", {"BS": "甲" * 100}, None), [], "100 >= 70: as before the flag existed")
        self.assertEqual(self.sections("Chi", {"BS": "甲" * 60}, None), ["BS"])

    def test_a_size_that_is_not_a_positive_number_is_not_a_size(self):
        for junk in (0, -5, True, "300", 2.5):
            with self.subTest(junk=junk):
                self.assertEqual(self.sections("Chi", {"BS": "甲" * 100}, junk), [], "falls back to 140")

    def test_in_english_the_recorded_size_is_the_chars_of_the_words_the_prompt_asked_for(self):
        chars = OF.chars_for_words(300)                                   # 400: the prompt asked 300 words, so the floor is 150 words
        self.assertEqual(self.sections("Eng", {"BS": "word " * 100}, chars), ["BS"])
        self.assertEqual(self.sections("Eng", {"BS": "word " * 150}, chars), [])
        self.assertEqual(self.sections("Eng", {"BS": "word " * 100}, None), [], "100 words >= 52.5, the floor of 140 characters' worth: as before")
        self.assertEqual(self.sections("Eng", {"BS": "word " * 50}, None), ["BS"])


if __name__ == "__main__":
    unittest.main(verbosity=1)
