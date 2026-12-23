"""A. The product runs alone.

Three things are held here. Nothing that ships imports the first product or reaches a provider anywhere but the one counted place. The record of
what was copied from the first product (docs/PROVENANCE.json) matches the files, with no git and no first product needed to check it. And the
package the packer builds, unpacked into an empty folder outside the product, starts from its own entries: the check, the offline demo from the
command line, the saved session exported again with no model, and the page through Streamlit's harness, all with no PYTHONPATH, the copy that
runs being the unpacked one, the first product's package out of reach, and no request sent to a provider.

What this cannot show: a fresh `pip install -r requirements.txt` on the company's machine, the company's template, and a real model. The child
processes use the interpreter that runs the tests, with the packages it already has."""
from __future__ import annotations

import ast
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Tuple

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import make_package                                                           # noqa: E402

RECORD = ROOT / "docs" / "PROVENANCE.json"
#: what the product may import besides Python's own library and itself: requirements.txt, by import name
THIRD_PARTY = {"pandas", "openpyxl", "pptx", "yaml", "lxml", "jieba", "PIL", "tqdm", "streamlit", "openai", "httpx"}
OWN = {"fdd_agentic", "tests", "make_package", "run_gate"}
_ENV = ("PYTHONPATH", "PYTHONHOME", "FDD_AGENTIC_HOME", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_DATA", "FDD_AGENTIC_SYNC",
        "FDD_AGENTIC_OFFLINE", "FDD_RESPONSE_CACHE")


def shipped() -> List[Path]:
    return make_package.chosen()


def shipped_python() -> List[Path]:
    return [p for p in shipped() if p.suffix == ".py"]


def lf_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes().replace(b"\r\n", b"\n")).hexdigest()


def imports_of(path: Path) -> List[Tuple[str, int]]:
    """(module, line) of every absolute import of a file, wherever in the file it stands."""
    out: List[Tuple[str, int]] = []
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"), filename=str(path))):
        if isinstance(node, ast.Import):
            out += [(alias.name, node.lineno) for alias in node.names]
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            out.append((node.module, node.lineno))
    return out


class OnItsOwn(unittest.TestCase):
    """What can be read off the files that ship."""

    def test_nothing_that_ships_imports_the_first_product(self):
        stdlib = getattr(sys, "stdlib_module_names", None)                    # Python 3.10 and later
        found = []
        for path in shipped_python():
            for module, line in imports_of(path):
                top = module.split(".")[0]
                if top == "fdd_utils":
                    found.append(f"{path.relative_to(ROOT)}:{line} imports the first product ({module})")
                elif stdlib is not None and top not in stdlib and top not in OWN and top not in THIRD_PARTY:
                    found.append(f"{path.relative_to(ROOT)}:{line} imports {module}, which is neither this product nor in requirements.txt")
        self.assertEqual(found, [])
        self.assertGreater(len(shipped_python()), 90)

    def test_what_is_imported_is_what_requirements_txt_installs(self):
        wanted = set()
        for line in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines():
            name = re.split(r"[<>=!~;\s\[]", line.strip(), maxsplit=1)[0]
            if name and not line.strip().startswith("#"):
                wanted.add(name.lower())
        by_import = {"pptx": "python-pptx", "yaml": "pyyaml", "PIL": "pillow"}
        self.assertEqual(wanted, {by_import.get(name, name).lower() for name in THIRD_PARTY})
        used = {module.split(".")[0] for path in shipped_python() for module, _ in imports_of(path)} & THIRD_PARTY
        self.assertEqual(used, THIRD_PARTY)                                  # nothing is asked for that the code does not import

    def test_no_relative_import_climbs_out_of_the_package(self):
        package = ROOT / "fdd_agentic"
        climbed = []
        for path in shipped_python():
            if package not in path.parents:
                continue
            depth = len(path.relative_to(package).parts)                     # ui/page.py -> 2: one dot is ui/, two dots is fdd_agentic/
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.ImportFrom) and node.level > depth:
                    climbed.append(f"{path.relative_to(ROOT)}:{node.lineno}")
        self.assertEqual(climbed, [])

    def test_a_provider_is_called_from_one_place_and_the_model_is_asked_from_one_place(self):
        sdk, asked, built, changes_path, asks_git = [], [], [], [], []
        for path in shipped_python():
            name = path.relative_to(ROOT).as_posix()
            if not name.startswith("fdd_agentic/"):
                continue
            text = path.read_text(encoding="utf-8")
            sdk += [name] * len(re.findall(r"chat\.completions\.create", text))
            asked += [name] * len(re.findall(r"\bprovider\.complete\(", text))
            if re.search(r"\b(?:Azure)?OpenAI\(", text) or re.search(r"^\s*(?:import httpx|import openai|from openai import)", text, re.M):
                built.append(name)
            if re.search(r"\bsys\.path\.(?:insert|append|extend)\(", text):
                changes_path.append(name)
            if re.search(r"""\[\s*["']git["']""", text):
                asks_git.append(name)
        self.assertEqual(sdk, ["fdd_agentic/ai/client.py"])                  # the provider's SDK: one call site, counted by offline.py
        self.assertEqual(asked, ["fdd_agentic/runtime/loop.py"])             # the model is asked by the one loop, whoever the caller is
        self.assertEqual(built, ["fdd_agentic/ai/client.py"])
        self.assertEqual(changes_path, [])                                   # the package never adds a folder to the import path
        self.assertEqual(asks_git, [])                                       # and never asks git, whose answer here would be the first product's
        client = (ROOT / "fdd_agentic" / "ai" / "client.py").read_text(encoding="utf-8")
        send = client[client.index("    def _send("):]
        self.assertLess(send.index("_offline.note_attempt("), send.index("chat.completions.create"))        # counted before it is called

    def test_private_files_are_kept_out_of_version_control(self):
        ignored = {line.strip() for line in (ROOT / ".gitignore").read_text(encoding="utf-8").splitlines() if line.strip() and not line.startswith("#")}
        for pattern in ("/config.yml", "/data/", "/dist/", "/templates/*"):
            self.assertIn(pattern, ignored)
        self.assertIn("!/templates/README.md", ignored)                      # the note that says where the template goes is the one file kept


class TheRecord(unittest.TestCase):
    """docs/PROVENANCE.json against the files, with nothing else to consult."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.record = json.loads(RECORD.read_text(encoding="utf-8"))

    def package_files(self) -> List[str]:
        return sorted(p.relative_to(ROOT).as_posix() for p in shipped() if p.relative_to(ROOT).parts[0] == "fdd_agentic")

    def test_every_file_of_the_package_is_accounted_for_once(self):
        record = self.record
        from fdd_agentic import version
        self.assertEqual(record["base"], version.BASE_REVISION)
        groups = [set(record["copied"]), set(record["derived"]), set(record["written_here"])]
        self.assertEqual(sum(len(g) for g in groups), len(set().union(*groups)))                       # no file is in two groups
        self.assertEqual(sorted(set().union(*groups)), self.package_files())
        self.assertEqual(record["counts"], {"copied": len(record["copied"]), "derived": len(record["derived"]),
                                            "written_here": len(record["written_here"]), "dropped": len(record["dropped"]),
                                            "as_copied": sum(1 for e in record["copied"].values() if e["state"] == "as copied"),
                                            "changed_here": sum(1 for e in record["copied"].values() if e["state"] == "changed here")})

    def test_a_copied_file_is_as_the_record_says(self):
        wrong = []
        for name, entry in self.record["copied"].items():
            now = lf_sha256(ROOT / name)
            if now != entry["sha256"]:
                wrong.append(f"{name}: edited since the record was written (give the reason in dev/port_from_v1.py CHANGED, then --record)")
            elif entry["state"] == "as copied" and now != entry["copied_sha256"]:
                wrong.append(f"{name}: recorded as copied and it is not the copied file")
            elif entry["state"] == "changed here" and (now == entry["copied_sha256"] or len(str(entry.get("why") or "")) < 20):
                wrong.append(f"{name}: recorded as changed here with no change or no reason")
            if not re.fullmatch(r"[0-9a-f]{40}", str(entry.get("blob") or "")) or not str(entry.get("from") or ""):
                wrong.append(f"{name}: the record does not say which file and blob of the first product it came from")
        for name, entry in self.record["derived"].items():
            if lf_sha256(ROOT / name) != entry["sha256"] or not entry.get("from") or not entry.get("how"):
                wrong.append(f"{name}: derived file edited since the record was written, or its origin is not stated")
        self.assertEqual(wrong, [])

    def test_what_was_dropped_is_gone_and_says_why(self):
        for name, entry in self.record["dropped"].items():
            self.assertFalse((ROOT / name).exists(), name)
            self.assertTrue(entry.get("from") and len(str(entry.get("why") or "")) > 10, name)

    def test_the_layers_that_decided_for_the_writer_were_not_brought_along(self):
        """The first product's controller, its per-account write and repair, its second-model graph, its verifier of free sentences and its
        flags have no copy here: what they decided is the agent's, through tools."""
        origins = {entry["from"] for entry in self.record["copied"].values()}
        for left_behind in ("fdd_utils/agent/controller.py", "fdd_utils/agent/book.py", "fdd_utils/agent/workspace.py", "fdd_utils/agent/flag.py",
                            "fdd_utils/agent/knowledge.py", "fdd_utils/agent/routing.py", "fdd_utils/agent/tools.py", "fdd_utils/ai/claims.py",
                            "fdd_utils/agent/graph.py", "fdd_utils/agent/harness.py"):
            self.assertNotIn(left_behind, origins)
        names = {Path(name).name for name in self.package_files()}
        self.assertFalse(names & {"controller.py", "book.py", "workspace.py", "flag.py", "knowledge.py", "routing.py", "claims.py", "graph.py",
                                  "harness.py"})


class TheDocuments(unittest.TestCase):
    """The pages written from the code say what the code says now, and the commands they give exist."""

    def test_the_tools_page_is_the_registry(self):
        from fdd_agentic import cli
        page = (ROOT / "docs" / "TOOLS.md").read_text(encoding="utf-8")
        block = page.split("<!-- tools:begin -->", 1)[1].split("<!-- tools:end -->", 1)[0].strip().splitlines()
        self.assertEqual(block, "\n".join(cli.tool_lines(markdown=True)).strip().splitlines(),
                         "docs/TOOLS.md is behind the registry: python fdd_agent.py tools --markdown, between the two markers")

    def test_the_trace_page_is_the_run_the_code_makes_now(self):
        """The calls of docs/TRACE.md, in order, are those of a fresh run. What a call answered is not compared (a fill percentage can differ
        by machine): only what was called, and how the run ended."""
        import re
        from tests import show_trace
        page = (ROOT / "docs" / "TRACE.md").read_text(encoding="utf-8")
        seen = show_trace.run()
        now = [(str(call["n"]), call["tool"]) for turn in seen["turns"] for call in turn["calls"]]
        self.assertEqual(re.findall(r"^   #(\d+)\s+(\w+)\(", page, flags=re.M), now, "docs/TRACE.md is behind: python -m tests.show_trace --markdown > docs/TRACE.md")
        self.assertIn(f"delivery decided by Python: {seen['delivery']}", page)
        self.assertEqual(seen["provider"]["sent"], 0)

    def test_the_counts_the_pages_quote_are_the_records(self):
        from fdd_agentic.tools import build_registry
        counts = json.loads((ROOT / "docs" / "PROVENANCE.json").read_text(encoding="utf-8"))["counts"]
        said = (f"{counts['copied']} copied ({counts['as_copied']} untouched, {counts['changed_here']} changed, each with its reason), {counts['derived']} derived, "
                f"{counts['written_here']} written here")
        self.assertIn(said, (ROOT / "docs" / "ARCHITECTURE.md").read_text(encoding="utf-8"))
        tools = len(build_registry().tools)
        self.assertIn(f"the {tools} tools the agent calls", (ROOT / "README.md").read_text(encoding="utf-8"))
        self.assertEqual((ROOT / "docs" / "TOOLS.md").read_text(encoding="utf-8").count("\n### `"), tools)

    def test_every_command_the_pages_give_is_one_the_command_line_has(self):
        import contextlib
        import io
        import re
        from fdd_agentic import cli
        named = set()
        for path in [ROOT / "README.md"] + sorted((ROOT / "docs").glob("*.md")):
            named |= set(re.findall(r"python fdd_agent\.py ([a-z][a-z-]*)", path.read_text(encoding="utf-8")))
        self.assertTrue({"check", "demo", "run", "review", "export"} <= named, named)
        for name in sorted(named):
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as stop:
                cli.build_parser().parse_args([name, "--help"])
            self.assertEqual(stop.exception.code, 0, f"the pages give `python fdd_agent.py {name}`, which the command line does not have")
        for module in ("fdd_agentic.inspect_pptx", "tests.show_trace"):                         # the two `python -m` lines the pages give
            self.assertTrue((ROOT / (module.replace(".", "/") + ".py")).exists(), module)


class ThePacker(unittest.TestCase):
    """What the packer lets through."""

    def test_the_list_is_what_ships_and_none_of_it_is_private(self):
        paths = shipped()
        names = [p.relative_to(ROOT).as_posix() for p in paths]
        self.assertEqual(make_package.missing(), [])
        self.assertEqual(make_package.refused(paths), [])
        for needed in ("fdd_app.py", "fdd_agent.py", "run_gate.py", "requirements.txt", "config.example.yml", "README.md", "start_app.bat",
                       "start_app.command", "templates/README.md", "docs/PROVENANCE.json", "fdd_agentic/mappings.yml", "tests/test_independent.py",
                       ".gitignore", ".streamlit/config.toml"):
            self.assertIn(needed, names)
        for name in names:
            parts = name.split("/")
            self.assertNotIn(parts[0], ("data", "dist", "dev", ".git"), name)
            self.assertNotIn(parts[-1], ("config.yml", "template.pptx", "session.json", "events.jsonl", "usage.jsonl"), name)
            self.assertTrue(name in (".gitignore", ".streamlit/config.toml") or Path(name).suffix in (".py", ".yml", ".md", ".json", ".txt", ".bat", ".command"), name)

    def test_a_private_file_put_among_them_stops_the_build(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "fdd_agentic").mkdir()
            (root / "data" / "sessions").mkdir(parents=True)
            fine = root / "fdd_agentic" / "ok.py"
            fine.write_text("x = 1\n", encoding="utf-8")
            key = root / "fdd_agentic" / "settings.yml"
            key.write_text("dashscope:\n  api_key: " + "sk-" + "a1B2c3D4" * 4 + "\n", encoding="utf-8")
            example = root / "fdd_agentic" / "example.yml"
            example.write_text('dashscope:\n  api_key: ""\nlocal:\n  api_key: "not-needed"\n', encoding="utf-8")
            others = []
            for name in ("config.yml", "templates/template.pptx", "data/sessions/session.json", "fdd_agentic/book.xlsx", "fdd_agentic/run.jsonl",
                         "docs/photo.png"):
                path = root / name
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(b"x")
                others.append(path)
            real_root = make_package.ROOT
            make_package.ROOT = root
            try:
                refused = dict(make_package.refused([fine, key, example] + others))
            finally:
                make_package.ROOT = real_root
        self.assertEqual(sorted(refused), sorted(["config.yml", "templates/template.pptx", "data/sessions/session.json", "fdd_agentic/book.xlsx",
                                                  "fdd_agentic/run.jsonl", "docs/photo.png", "fdd_agentic/settings.yml"]))
        self.assertIn("credential", refused["fdd_agentic/settings.yml"])


class InACleanFolder(unittest.TestCase):
    """The package unpacked where there is nothing else, run from its own entries by child processes that are given no import path."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.base = Path(tempfile.mkdtemp(prefix="fdd-agent-clean-")).resolve()
        if ROOT in cls.base.parents or cls.base == ROOT:                     # a temp folder set inside the product would prove nothing
            raise unittest.SkipTest(f"the temporary folder {cls.base} is inside the product folder")
        cls.zip = cls.base / "package" / "fdd-agent.zip"
        built = subprocess.run([sys.executable, str(ROOT / "make_package.py"), "--out", str(cls.zip)], cwd=str(ROOT), env=cls.env(), capture_output=True,
                               text=True, encoding="utf-8", errors="replace")
        if built.returncode != 0:
            raise AssertionError(f"the package was not built:\n{built.stdout}\n{built.stderr}")
        cls.built = built.stdout
        with zipfile.ZipFile(cls.zip) as archive:
            cls.names = archive.namelist()
            archive.extractall(cls.base / "unpacked")
        cls.home = cls.base / "unpacked" / "fdd-agent"
        cls.drivers = cls.base / "drivers"                                   # test drivers live outside the unpacked product
        cls.drivers.mkdir()

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(cls.base, ignore_errors=True)

    @staticmethod
    def env(**more: str) -> Dict[str, str]:
        env = {k: v for k, v in os.environ.items() if k not in _ENV}
        env.update(PYTHONIOENCODING="utf-8", PYTHONDONTWRITEBYTECODE="1", **more)
        return env

    def run_in_home(self, *args: str, **env: str) -> "subprocess.CompletedProcess[str]":
        return subprocess.run([sys.executable, *args], cwd=str(self.home), env=self.env(**env), capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=900)

    def said(self, done: "subprocess.CompletedProcess[str]") -> str:
        return f"exit {done.returncode}\n{done.stdout[-3000:]}\n{done.stderr[-3000:]}"

    def test_1_the_archive_holds_the_product_and_nothing_private(self):
        self.assertTrue(self.home.is_dir(), self.names[:5])
        inside = sorted(p.relative_to(self.home).as_posix() for p in self.home.rglob("*") if p.is_file())
        self.assertEqual(sorted(n.split("/", 1)[1] for n in self.names), inside)
        listing = json.loads((self.home / "MANIFEST.json").read_text(encoding="utf-8"))
        self.assertEqual(sorted(list(listing["files"]) + ["MANIFEST.json"]), sorted(inside))
        for name in inside:
            self.assertFalse(name.startswith(("data/", "dist/", "dev/")) or name in ("config.yml", "templates/template.pptx"), name)
            self.assertNotIn(Path(name).suffix.lower(), (".pptx", ".xlsx", ".xlsm", ".jsonl", ".log", ".png", ".jpg", ".pdf", ".pyc"), name)
        for name, digest in listing["files"].items():
            self.assertEqual(lf_sha256(self.home / name), digest, name)
        again = self.base / "package" / "again.zip"
        subprocess.run([sys.executable, str(ROOT / "make_package.py"), "--out", str(again)], cwd=str(ROOT), env=self.env(), capture_output=True, check=True)
        with zipfile.ZipFile(self.zip) as a, zipfile.ZipFile(again) as b:    # the same files give the same archive, whatever it is called
            self.assertEqual([(i.filename.split("/", 1)[1], i.CRC, i.date_time) for i in a.infolist()],
                             [(i.filename.split("/", 1)[1], i.CRC, i.date_time) for i in b.infolist()])

    def test_2_the_check_passes_there_and_the_first_product_is_out_of_reach(self):
        done = self.run_in_home("fdd_agent.py", "check")
        self.assertEqual(done.returncode, 0, self.said(done))
        self.assertIn("check passed", done.stdout)
        self.assertIn("is not loaded: this product runs on its own", done.stdout)
        self.assertIn(f"product folder {self.home}", done.stdout)
        self.assertRegex(done.stdout, r"page settings  .*config\.toml  \(found\)")
        self.assertIn("a report may use 200 model calls, 12,000,000 tokens, 60 minutes; one request up to 120,000 tokens, 800,000 in any minute  (config.yml sets none of these)", done.stdout)
        probe = self.drivers / "probe.py"
        probe.write_text(
            "import json, os, sys\n"
            "sys.path.insert(0, os.getcwd())\n"
            "import fdd_agentic\n"
            "try:\n"
            "    import fdd_utils\n"
            "    old = fdd_utils.__file__\n"
            "except ImportError:\n"
            "    old = None\n"
            "print(json.dumps({'package': os.path.realpath(fdd_agentic.__file__), 'old': old, 'path': sys.path}))\n", encoding="utf-8")
        done = self.run_in_home(str(probe))
        self.assertEqual(done.returncode, 0, self.said(done))
        seen = json.loads(done.stdout.strip().splitlines()[-1])
        self.assertIsNone(seen["old"])                                       # nothing on this interpreter's path leads to the first product
        self.assertTrue(seen["package"].startswith(os.path.realpath(self.home)), seen["package"])
        self.assertFalse([p for p in seen["path"] if p and os.path.realpath(p) == os.path.realpath(ROOT.parent)])

    def test_2b_files_left_over_from_an_older_copy_are_named_and_are_no_problem(self):
        """2026-12-22, the company's machine: the new files laid over the old folder left three there that the version no longer has. One of them did not
        import any more, `check` called it a problem, and the code it printed was nobody's."""
        clean = self.run_in_home("fdd_agent.py", "check")
        code = re.search(r"code (\w{12})", clean.stdout).group(1)
        old = self.home / "fdd_agentic" / "sources" / "investigate.py"
        old.write_text("from ..workbook.visibility import filter_visible\n", encoding="utf-8")
        try:
            done = self.run_in_home("fdd_agent.py", "check")
        finally:
            old.unlink()
        self.assertEqual(done.returncode, clean.returncode, self.said(done))
        self.assertIn(f"left over      1 file(s) of an earlier version, which nothing here uses. Without them the code is {code}. Delete them:\n  {old}", done.stdout)
        self.assertNotIn("PROBLEM", done.stdout)

    def test_3_the_demo_report_is_made_from_the_command_line_then_exported_again_with_no_model(self):
        out = self.base / "cli-out"
        done = self.run_in_home("fdd_agent.py", "demo", "--out", str(out), "--quiet")
        self.assertEqual(done.returncode, 0, self.said(done))
        self.assertIn("run ended      submitted", done.stdout)
        self.assertIn("provider requests this process: 0 attempted, 0 sent", done.stdout)
        deck = Path(re.search(r"^deck\s+(.+)$", done.stdout, re.M).group(1).strip())
        session_folder = Path(re.search(r"^session folder\s+(.+)$", done.stdout, re.M).group(1).strip())
        self.assertTrue(session_folder.is_relative_to(self.home / "data" / "sessions"), session_folder)       # its own data folder, made on first use
        for path in (deck, Path(str(deck) + ".lineage.json"), Path(str(deck) + ".delivery.json"), session_folder / "session.json",
                     session_folder / "events.jsonl"):
            self.assertTrue(path.is_file(), path)
        from pptx import Presentation
        slides = Presentation(str(deck)).slides
        self.assertEqual(len(slides), 4)                                     # balance sheet, income statement, QoE, NAV
        delivery = json.loads(Path(str(deck) + ".delivery.json").read_text(encoding="utf-8"))
        self.assertEqual(delivery["status"], "review_required")
        codes = {f["code"] for f in delivery["findings"]}
        self.assertTrue({"OFFLINE_DEMO_MODEL", "STAND_IN_TEMPLATE"} <= codes, codes)       # a demo deck says what it is
        again = self.run_in_home("fdd_agent.py", "export", session_folder.name, "--out", str(out / "again.pptx"))
        self.assertEqual(again.returncode, 0, self.said(again))
        self.assertIn("provider requests this process: 0 attempted, 0 sent", again.stdout)
        second = Path(re.search(r"^deck\s+(.+)$", again.stdout, re.M).group(1).strip())
        self.assertEqual(len(Presentation(str(second)).slides), 4)
        trace = self.run_in_home("fdd_agent.py", "trace", session_folder.name)
        self.assertEqual(trace.returncode, 0, self.said(trace))
        for tool in ("read_report", "get_account_evidence", "write_section", "preview_report", "submit_report"):
            self.assertIn(tool, trace.stdout)

    def test_4_the_page_makes_a_report_there_and_opens_it_again(self):
        try:
            import streamlit.testing.v1  # noqa: F401
        except Exception as exc:                                             # noqa: BLE001
            self.skipTest(f"Streamlit's test harness is not available here ({type(exc).__name__})")
        driver = self.drivers / "drive_page.py"
        driver.write_text(_PAGE_DRIVER, encoding="utf-8")
        done = self.run_in_home(str(driver), FDD_AGENTIC_SYNC="1")
        self.assertEqual(done.returncode, 0, self.said(done))
        seen: Dict[str, Any] = json.loads(done.stdout.strip().splitlines()[-1])
        self.assertTrue(seen["package"].startswith(os.path.realpath(self.home)), seen["package"])
        self.assertEqual(seen["exceptions"], [])
        self.assertEqual((seen["outcome"], seen["deck_status"], seen["deck_is_a_zip"]), ("submitted", "review_required", True))
        self.assertEqual((seen["reopened"], seen["second_deck_status"], seen["runs_after_reopen"]), (seen["session"], "review_required", seen["runs"]))
        self.assertEqual(seen["provider"], {"attempted": 0, "sent": 0})
        self.assertFalse(seen["old_package_loaded"])
        self.assertTrue(Path(seen["session_folder"]).is_relative_to(self.home / "data" / "sessions"), seen["session_folder"])


#: run by a child process whose working folder is the unpacked product, as `streamlit run fdd_app.py` would be started there
_PAGE_DRIVER = r'''
import json, os, sys
sys.path.insert(0, os.getcwd())                 # `streamlit run` puts the folder of the script first on the import path; the harness does not
from streamlit.testing.v1 import AppTest

APP = os.path.join(os.getcwd(), "fdd_app.py")   # the harness reads a relative path against the file that calls it: this driver lives elsewhere


def draw(at):
    at.run()
    return at


exceptions = []
at = draw(AppTest.from_file(APP, default_timeout=600))
exceptions += [str(e.value)[:400] for e in at.exception]
from fdd_agentic import paths
from fdd_agentic.demo.databook import build_demo_databook
at.session_state["temp_path"] = build_demo_databook(str(paths.uploads_dir() / "demo-databook.xlsx"))   # in place as an upload puts it
at.session_state["uploaded_filename"] = "demo-databook.xlsx"
draw(at)
at.button(key="process_data_main").click()
draw(at)
exceptions += [str(e.value)[:400] for e in at.exception]
session = at.session_state["report"]
deck = at.session_state["deck"]
first = {"session": session.id, "outcome": session.outcome["status"], "runs": len(session.runs), "deck_status": deck["status"],
         "deck_is_a_zip": deck["data"][:2] == b"PK", "session_folder": str(session.folder)}

# a second visit, after the server was started again: the report is opened from its page's address and its deck made again, with no model
from fdd_agentic import product
from fdd_agentic.ui import runner
runner._RUNS.clear()
at = AppTest.from_file(APP, default_timeout=600)
at.query_params["report"] = product.page_key(session)
draw(at)
at.button(key="make_deck").click()
draw(at)
exceptions += [str(e.value)[:400] for e in at.exception]
opened = at.session_state["report"]

import fdd_agentic
from fdd_agentic import offline
print(json.dumps(dict(first, reopened=opened.id, runs_after_reopen=len(opened.runs), second_deck_status=at.session_state["deck"]["status"],
                      exceptions=exceptions, provider=offline.totals(), old_package_loaded="fdd_utils" in sys.modules,
                      package=os.path.realpath(fdd_agentic.__file__))))
'''


if __name__ == "__main__":
    unittest.main()
