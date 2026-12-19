"""config_report.py: the report a person pastes back must hold no secret, and --set-flash-default must change one line and nothing else.

    python ad-hoc/workbench/test_config_report.py
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import config_report as cr  # noqa: E402

TEXT = '''# a comment that stays
default:
  ai_provider: "dashscope"
  model: "dashscope_qwen3.7-max"   # starts here
dashscope:
  api_key: "sk-THISISASECRETKEYVALUE0123456789"
  api_base: "https://gateway.example.internal/aiworkbench/openAi/v1"
  charge_code: "9999"
  available_models:
    - id: "dashscope_deepseek-v4-flash-0731"
      kind: chat
      label: "Flash"
    - id: "dashscope_qwen3.7-max"
      kind: chat
      label: "Qwen"
workbench:
  api_key: ""
workbench:
  api_key: "another-secret"
'''
EXAMPLE = TEXT.replace("sk-THISISASECRETKEYVALUE0123456789", "").replace("https://gateway.example.internal/aiworkbench/openAi/v1", "")


def files(tmp: str):
    cfg, ex = Path(tmp) / "config.yml", Path(tmp) / "config.example.yml"
    cfg.write_text(TEXT, encoding="utf-8")
    ex.write_text(EXAMPLE, encoding="utf-8")
    return cfg, ex


class Redacted(unittest.TestCase):
    """2026-12-16, the owner: a copy of the whole config.yml with the links and keys taken out, to pass on, and the settings nothing reads any more named."""
    FAKE = {"demo": {"filename": "Some Client Ltd confidential databook.xlsx", "progress_duration_seconds": 3},
            "dashscope": {"api_key": "synthetic-credential-0001", "api_base": "https://gw.invalid/v1", "charge_code": "X-123", "chat_model": "dashscope_qwen3.7-max",
                          "contact": "someone@client-name.com", "folder": "D:\\Clients\\Acme\\books", "relay": "10.20.30.40", "host": "relay.corp.example.cn",
                          "available_models": [{"id": "dashscope_deepseek-v4-flash-0731", "label": "Flash", "price_in": 1.0}], "header_names": {"charge_code": "x-private-header"}},
            "agent": {"max_steps": 12, "nav_qoe": False, "profile": "", "findings_role": "escalation"},
            "agents": {"1_Generator": {"temperature": 0.2}}}

    def test_nothing_that_must_stay_on_the_machine_is_in_the_copy_and_what_may_be_read_is(self):
        text = yaml_text(cr.redact(self.FAKE))
        for leak in ("Some Client", "synthetic-credential", "gw.invalid", "X-123", "client-name.com", "Acme", "10.20.30.40", "corp.example", "x-private-header"):
            self.assertNotIn(leak, text)
        for kept in ("dashscope_qwen3.7-max", "dashscope_deepseek-v4-flash-0731", "max_steps: 12", "nav_qoe: false", "findings_role: escalation", "price_in: 1.0", "progress_duration_seconds: 3"):
            self.assertIn(kept, text)
        self.assertIn("api_key: <hidden, 25 chars>", text)
        self.assertIn("profile: ''", text, "an empty setting stays empty, so an unset key and a set key can be told apart")

    def test_a_key_no_py_names_is_found_and_a_key_the_code_reads_is_not(self):
        text = 'config.get("agent"); a.get("max_steps"); b["nav_qoe"]; c.get("findings_role"); ("dashscope", "chat_model", "api_key", "available_models", "price_in", "label")'
        found = cr.unnamed(cr.flatten(self.FAKE), text)
        self.assertEqual(found.get("agents"), 1, "a block nothing names is reported once, at its shallowest key, with the count under it")
        self.assertEqual(found.get("agent.profile"), 1, "a key of a block the code reads that the code never writes is reported on its own")
        for read in ("agent.max_steps", "agent.nav_qoe", "agent.findings_role", "dashscope.chat_model"):
            self.assertNotIn(read, found)
        self.assertEqual([k for k in found if "flash" in k.lower() or "qwen" in k.lower() or "available_models" in k], [], "the id of a listed model is data, not a key the code must name")

    def test_the_report_names_what_nothing_reads_and_the_copy_is_written_on_request(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, ex = files(tmp)
            text = cr.report(cfg, ex)
            self.assertIn("NOT NAMED BY ANY .py", text)
            target = Path(tmp) / "out" / "copy.yml"
            self.assertEqual(cr.main(["--config", str(cfg), "--example", str(ex), "--redacted-copy", str(target)]), 0)
            copy = target.read_text(encoding="utf-8")
        self.assertNotIn("THISISASECRET", copy)
        self.assertIn("dashscope_qwen3.7-max", copy)


class Flags(unittest.TestCase):
    def test_the_writer_that_looks_is_read_back_with_its_rounds(self):
        """agent.adaptive_research (2026-12-18): the company machine's file is edited by hand before a paid run, and the report is how it is read back."""
        self.assertIn("adaptive_research=False  research_rounds=1", "\n".join(cr.effective({})))
        on = "\n".join(cr.effective({"agent": {"research": True, "adaptive_research": True, "research_rounds": 2}}))
        self.assertIn("research=True  adaptive_research=True  research_rounds=2", on)


def yaml_text(obj) -> str:
    import yaml
    return yaml.safe_dump(obj, allow_unicode=True, sort_keys=False)


class Prune(unittest.TestCase):
    """2026-12-16, the owner: what is settled goes in the code, what is out of date goes. `--prune` takes out the settings no .py names (that the example does not carry) and the agent
    keys that are the code's own default, and nothing else; the file is read back and put back when anything else moved."""
    TEXT = '''# kept comment
default:
  ai_provider: "dashscope"
  model: "dashscope_deepseek-v4-flash-0731"
dashscope:
  api_key: "synthetic-cred-0001"
  api_base: "https://gw.invalid/v1"
  kIdentity_Id: "synthetic-identity"
  available_models:
    - id: "dashscope_deepseek-v4-flash-0731"
      kind: chat
      label: "Flash"
agents:
  1_Generator:
    temperature: 0.7
    max_tokens: 1400
  agent_1: 1_Generator
embedding:
  size: 1536
logging:
  level: INFO
  max_log_files: 30
agent:
  max_steps: 12
  max_tokens: 80000     # this machine's own choice
  survey: false
  prepared_write: true
  seed_facts: false
  research_lookups: 3
  models:
    primary:
      provider: ''
'''
    EXAMPLE = ROOT / "fdd_utils" / "config.example.yml"

    def run_prune(self, tmp, text=None):
        path = Path(tmp) / "config.yml"
        path.write_text(text or self.TEXT, encoding="utf-8")
        return path, cr.prune(path, self.EXAMPLE)

    def test_it_takes_out_what_nothing_reads_and_what_is_the_codes_default_and_nothing_else(self):
        with tempfile.TemporaryDirectory() as tmp:
            path, said = self.run_prune(tmp)
            self.assertTrue(said.startswith("TAKEN OUT"), said)
            after, _ = cr.load(path)
            text = path.read_text(encoding="utf-8")
            self.assertEqual(sorted(p.name for p in Path(tmp).iterdir() if ".bak-" in p.name).__len__(), 1, "a copy of the original is kept")
            self.assertEqual(next(p for p in Path(tmp).iterdir() if ".bak-" in p.name).read_text(encoding="utf-8"), self.TEXT)
        self.assertNotIn("temperature", text)
        self.assertNotIn("embedding", after)
        self.assertEqual(after["logging"], {"level": "INFO"})
        self.assertEqual(sorted(after["agent"]), ["max_tokens", "models", "survey"], "max_tokens differs from the code's, survey is off where the code has it on: this machine's choices stay")
        self.assertEqual(after["agents"], {"agent_1": "1_Generator"}, "a key the code names is not taken out, even when what it points to is gone")
        self.assertEqual(after["dashscope"]["kIdentity_Id"], "synthetic-identity", "the gateway's identity is read by the client under another spelling of its name")
        self.assertIn("# kept comment", text)
        self.assertIn("# this machine's own choice", text)
        for line in ("agent.max_steps", "agent.prepared_write", "agent.seed_facts", "agent.research_lookups", "agents.1_Generator", "embedding", "logging.max_log_files"):
            self.assertIn(line, said)

    def test_a_flag_that_is_on_in_the_code_is_the_codes_default_when_the_file_says_true_and_a_choice_when_it_says_false(self):
        """2026-12-16: survey, buyside, harness and overview_fit are on unless the config says false, so the company's `true` is the code's own and goes, and a `false` is its choice."""
        self.assertEqual(cr.equal_to_code({"agent": {"survey": True, "buyside": False, "overview_fit": True, "nav_qoe": True}}), {"survey": True, "overview_fit": True, "nav_qoe": True})
        self.assertEqual(cr.equal_to_code({"agent": {"nav_qoe": False}}), {}, "nav_qoe is on in the code since 2026-12-16: a false is the machine's own choice")

    def test_a_second_run_has_nothing_to_take_out(self):
        with tempfile.TemporaryDirectory() as tmp:
            path, _ = self.run_prune(tmp)
            self.assertTrue(cr.prune(path, self.EXAMPLE).startswith("nothing to take out"))

    def test_the_file_is_put_back_when_what_the_app_would_do_differs_after_it(self):
        from unittest import mock
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "config.yml"
            path.write_text(self.TEXT, encoding="utf-8")
            with mock.patch.object(cr, "effective", side_effect=[["before"], ["after"]]):
                said = cr.prune(path, self.EXAMPLE)
            self.assertTrue(said.startswith("RESTORED"), said)
            self.assertEqual(path.read_text(encoding="utf-8"), self.TEXT)

    def test_a_file_with_a_block_written_twice_is_left_alone(self):
        with tempfile.TemporaryDirectory() as tmp:
            path, said = self.run_prune(tmp, self.TEXT + "embedding:\n  size: 1\n")
            self.assertTrue(said.startswith("NOT CHANGED"), said)
            self.assertIn("embedding:\n  size: 1\n", path.read_text(encoding="utf-8"))

    def test_the_identity_of_a_gateway_is_never_shown(self):
        self.assertTrue(cr.secret("dashscope.kIdentity_Id", "TRNS_someone"))
        text = yaml_text(cr.redact({"dashscope": {"kIdentity_Id": "TRNS_someone", "chat_model": "dashscope_qwen3.7-max"}}))
        self.assertNotIn("TRNS_someone", text)
        self.assertIn("dashscope_qwen3.7-max", text)


class Masking(unittest.TestCase):
    def test_no_secret_host_or_code_reaches_the_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, ex = files(tmp)
            text = cr.report(cfg, ex, verbose=True, section="dashscope")
        for leak in ("THISISASECRET", "gateway.example", "9999", "another-secret"):
            self.assertNotIn(leak, text)
        self.assertIn("dashscope.api_key: set", text)

    def test_a_model_id_is_not_taken_for_a_key(self):
        self.assertFalse(cr.secret("default.model", "dashscope_deepseek-v4-flash-0731-with-a-long-suffix-xx"))
        self.assertTrue(cr.secret("x.token_value", "sk-abc"))

    def test_a_duplicate_top_level_block_is_named(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, ex = files(tmp)
            _data, dups = cr.load(cfg)
        self.assertEqual([k for k, _n in dups], ["workbench"])


class SetFlashDefault(unittest.TestCase):
    def test_one_line_changes_the_comment_and_the_rest_stay_and_a_copy_is_kept(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, _ex = files(tmp)
            result = cr.set_flash_default(cfg)
            after = cfg.read_text(encoding="utf-8")
            kept = list(Path(tmp).glob("config.yml.bak-*"))
        self.assertTrue(result.startswith("CHANGED"), result)
        self.assertIn('model: "dashscope_deepseek-v4-flash-0731"   # starts here', after)
        self.assertEqual(after.replace("dashscope_deepseek-v4-flash-0731", "dashscope_qwen3.7-max", 1), TEXT)
        self.assertEqual(len(kept), 1)

    def test_it_is_idempotent_and_refuses_when_there_is_no_single_flash_model(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, _ex = files(tmp)
            cr.set_flash_default(cfg)
            self.assertTrue(cr.set_flash_default(cfg).startswith("already set"))
            cfg.write_text(TEXT.replace("dashscope_deepseek-v4-flash-0731", "something-else"), encoding="utf-8")
            self.assertTrue(cr.set_flash_default(cfg).startswith("NOT CHANGED"))


# the company machine's shape: the default provider is not in the dropdown, so the app starts on the first entry (Pro here)
WORKBENCH_FIRST = (TEXT.replace('ai_provider: "dashscope"', 'ai_provider: "workbench"')
                   .replace('model: "dashscope_qwen3.7-max"', 'model: "gpt-6-luna"')
                   .replace('workbench:\n  api_key: ""\nworkbench:\n  api_key: "another-secret"\n', 'workbench:\n  api_key: "another-secret"\n')
                   .replace('    - id: "dashscope_deepseek-v4-flash-0731"\n',
                            '    - id: "dashscope_deepseek-v4-pro-0813"\n      kind: chat\n      label: "Pro"\n'
                            '    - id: "dashscope_deepseek-v4-flash-0731"\n'))


class StartsOnFlash(unittest.TestCase):
    def test_a_default_provider_that_is_not_in_the_dropdown_starts_the_app_on_the_first_entry(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(WORKBENCH_FIRST, encoding="utf-8")
            data, _ = cr.load(cfg)
            self.assertEqual(cr.starts_on(data)["model_name"], "dashscope_deepseek-v4-pro-0813")
            cfg.write_text(WORKBENCH_FIRST.replace('"gpt-6-luna"', '"dashscope_deepseek-v4-flash-0731"'), encoding="utf-8")
            data, _ = cr.load(cfg)
            self.assertEqual(cr.starts_on(data)["model_name"], "dashscope_deepseek-v4-pro-0813", "the model alone does not move it: the provider decides")

    def test_both_lines_are_set_and_the_session_starts_on_flash(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(WORKBENCH_FIRST, encoding="utf-8")
            result = cr.set_flash_default(cfg)
            after = cfg.read_text(encoding="utf-8")
            data, _ = cr.load(cfg)
            kept = list(Path(tmp).glob("config.yml.bak-*"))
        self.assertTrue(result.startswith("CHANGED"), result)
        self.assertEqual(cr.starts_on(data)["model_name"], "dashscope_deepseek-v4-flash-0731")
        restored = after.replace('ai_provider: "dashscope"', 'ai_provider: "workbench"', 1).replace(
            'model: "dashscope_deepseek-v4-flash-0731"   # starts here', 'model: "gpt-6-luna"   # starts here', 1)
        self.assertEqual(restored, WORKBENCH_FIRST, "nothing but those two lines moved")
        self.assertEqual(len(kept), 1)

    def test_a_file_that_already_says_flash_is_left_alone_whatever_its_quoting(self):
        unquoted = TEXT.replace('ai_provider: "dashscope"', "ai_provider: dashscope").replace(
            'model: "dashscope_qwen3.7-max"   # starts here', "model: dashscope_deepseek-v4-flash-0731")
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(unquoted, encoding="utf-8")
            result = cr.set_flash_default(cfg)
            text = cfg.read_text(encoding="utf-8")
            kept = list(Path(tmp).glob("config.yml.bak-*"))
        self.assertTrue(result.startswith("already set"), result)
        self.assertEqual((text, kept), (unquoted, []))

    def test_it_puts_the_file_back_when_flash_is_hidden_and_the_app_would_not_start_on_it(self):
        hidden = WORKBENCH_FIRST.replace('      kind: chat\n      label: "Flash"\n', '      kind: chat\n      label: "Flash"\n      listed: false\n')
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(hidden, encoding="utf-8")
            result = cr.set_flash_default(cfg)
            text = cfg.read_text(encoding="utf-8")
        self.assertTrue(result.startswith("RESTORED") or result.startswith("NOT CHANGED"), result)
        self.assertEqual(text, hidden)


class DropIgnoredBlocks(unittest.TestCase):
    def test_the_report_says_what_the_ignored_block_holds_without_showing_it(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, ex = files(tmp)
            text = cr.report(cfg, ex)
        self.assertIn("ignored 'workbench' block", text)
        self.assertNotIn("another-secret", text)

    def test_the_earlier_block_goes_and_what_the_app_reads_is_the_same(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, _ex = files(tmp)
            before, _ = cr.load(cfg)
            result = cr.drop_ignored_blocks(cfg)
            after, dups = cr.load(cfg)
            text = cfg.read_text(encoding="utf-8")
            kept = list(Path(tmp).glob("config.yml.bak-*"))
        self.assertTrue(result.startswith("REMOVED"), result)
        self.assertEqual((after, dups), (before, []))
        self.assertEqual(text.count("workbench:"), 1)
        self.assertIn("# a comment that stays", text)
        self.assertEqual(len(kept), 1)

    def test_a_block_the_scanner_cannot_cut_cleanly_puts_the_file_back(self):
        odd = "a: {x: 1,\ny: 2}\na: 3\nb: 1\n"
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(odd, encoding="utf-8")
            result = cr.drop_ignored_blocks(cfg)
            text = cfg.read_text(encoding="utf-8")
        self.assertTrue(result.startswith("RESTORED"), result)
        self.assertEqual(text, odd)

    def test_nothing_to_do_without_a_duplicate(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text("a: 1\nb: 2\n", encoding="utf-8")
            self.assertTrue(cr.drop_ignored_blocks(cfg).startswith("NOT CHANGED"))


COMPANY = '''# header comment
default:
  ai_provider: "workbench"
processing:
  # why this is off
  read_cell_styles: false   # slow once
  feedback_loop:
    enabled: false
    max_retries: 1
  enabled: true
analysis:
  variance_threshold_pct: 30
'''
COMPANY_EXAMPLE = COMPANY.replace("read_cell_styles: false", "read_cell_styles: true") + '''
# The agent block
# stays off until switched on
agent:
  enabled: false
  max_model_calls: 60   # runaway guard

dashscope:
  api_key: ""
'''


class SetOneValue(unittest.TestCase):
    def one(self, assignment: str, text: str = COMPANY):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(text, encoding="utf-8")
            result = cr.set_value(cfg, assignment)
            return result, cfg.read_text(encoding="utf-8"), len(list(Path(tmp).glob("config.yml.bak-*")))

    def test_one_line_changes_its_comment_stays_and_a_nested_key_of_the_same_name_is_not_touched(self):
        result, after, kept = self.one("processing.read_cell_styles=true")
        self.assertTrue(result.startswith("CHANGED"), result)
        self.assertEqual(after, COMPANY.replace("read_cell_styles: false", "read_cell_styles: true"))
        self.assertEqual(kept, 1)
        result, after, _ = self.one("processing.enabled=false")
        self.assertTrue(result.startswith("CHANGED"), result)
        self.assertEqual(after, COMPANY.replace("  enabled: true", "  enabled: false"), "the direct child, not feedback_loop.enabled")

    def test_a_setting_two_levels_down_is_found_by_its_path(self):
        result, after, _ = self.one("processing.feedback_loop.enabled=true")
        self.assertTrue(result.startswith("CHANGED"), result)
        self.assertEqual(after, COMPANY.replace("    enabled: false", "    enabled: true"))
        result, after, _ = self.one("processing.feedback_loop.max_retries=3")
        self.assertEqual(after, COMPANY.replace("max_retries: 1", "max_retries: 3"), result)

    def test_what_it_will_not_do_it_says_and_leaves_the_file_alone(self):
        for assignment, start in (("processing.read_cell_styles=false", "already set"), ("processing.nothing=1", "NOT CHANGED"),
                                  ("processing=1", "NOT CHANGED"),
                                  ("dashscope.api_key=x", "NOT CHANGED"), ("processing.read_cell_styles=[1]", "NOT CHANGED")):
            result, after, kept = self.one(assignment)
            self.assertTrue(result.startswith(start), (assignment, result))
            self.assertEqual((after, kept), (COMPANY, 0), assignment)

    def test_a_section_written_twice_is_refused(self):
        result, after, _ = self.one("default.ai_provider=dashscope", COMPANY + "default:\n  ai_provider: x\n")
        self.assertTrue(result.startswith("NOT CHANGED"), result)


class Backups(unittest.TestCase):
    def test_two_edits_in_one_command_keep_the_original_in_the_first_copy(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp) / "config.yml"
            cfg.write_text(COMPANY, encoding="utf-8")
            cr.set_value(cfg, "processing.read_cell_styles=true")
            cr.set_value(cfg, "processing.feedback_loop.max_retries=3")
            copies = sorted(Path(tmp).glob("config.yml.bak-*"))
            held = {c.name: c.read_text(encoding="utf-8") for c in copies}
        self.assertEqual(len(copies), 2)
        self.assertIn(COMPANY, held.values(), "one copy is the file as it was before any edit")


class AddSection(unittest.TestCase):
    def run_it(self, names, text: str = COMPANY):
        with tempfile.TemporaryDirectory() as tmp:
            cfg, ex = Path(tmp) / "config.yml", Path(tmp) / "config.example.yml"
            cfg.write_text(text, encoding="utf-8")
            ex.write_text(COMPANY_EXAMPLE, encoding="utf-8")
            result = cr.add_sections(cfg, ex, names)
            data, dups = cr.load(cfg)
            return result, cfg.read_text(encoding="utf-8"), data, dups

    def test_the_block_and_its_comment_are_appended_and_nothing_else_moves(self):
        result, after, data, dups = self.run_it(["agent"])
        self.assertTrue(result.startswith("ADDED agent"), result)
        self.assertTrue(after.startswith(COMPANY.rstrip("\n")))
        self.assertIn("# The agent block\n# stays off until switched on\nagent:\n  enabled: false\n  max_model_calls: 60   # runaway guard", after)
        self.assertEqual((data["agent"], data["processing"]["read_cell_styles"], dups), ({"enabled": False, "max_model_calls": 60}, False, []))
        self.assertNotIn("dashscope", after, "only the block asked for, not what follows it in the example")

    def test_a_block_the_file_has_a_credential_block_and_an_unknown_name_are_left_out(self):
        result, after, _data, _ = self.run_it(["analysis", "dashscope", "nothing"])
        self.assertTrue(result.startswith("NOT CHANGED"), result)
        self.assertEqual(after, COMPANY)
        for word in ("already in your file", "credentials", "no such block"):
            self.assertIn(word, result)


if __name__ == "__main__":
    unittest.main()
