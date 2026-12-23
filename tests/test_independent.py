"""A. The product runs alone: fdd_utils/ and fdd_app.py, and nothing else.

Nothing that ships imports what is not in it or in requirements.txt, or reaches a provider anywhere but the one counted place. And the package the
packer builds, unpacked into an empty folder elsewhere, starts from its own entries: the check, the offline demo from the command line, the saved
session exported again with no model, and the page through Streamlit's harness, all with no PYTHONPATH, the copy that runs being the unpacked one, and no
request sent to a provider.

What this cannot show: a fresh `pip install -r fdd_utils/requirements.txt` on the company's machine, the company's template, and a real model. The child
processes use the interpreter that runs the tests, with the packages it already has."""
from __future__ import annotations

import ast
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

#: what the product may import besides Python's own library and itself: requirements.txt, by import name
THIRD_PARTY = {"pandas", "openpyxl", "pptx", "yaml", "lxml", "jieba", "PIL", "tqdm", "streamlit", "openai", "httpx"}
_ENV = ("PYTHONPATH", "PYTHONHOME", "FDD_AGENTIC_HOME", "FDD_AGENTIC_CONFIG", "FDD_AGENTIC_TEMPLATE", "FDD_AGENTIC_DATA", "FDD_AGENTIC_SYNC",
        "FDD_AGENTIC_OFFLINE", "FDD_RESPONSE_CACHE")


def shipped() -> List[Path]:
    return make_package.chosen()


def shipped_python() -> List[Path]:
    return [p for p in shipped() if p.suffix == ".py"]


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

    def test_nothing_that_ships_imports_what_is_not_there(self):
        stdlib = getattr(sys, "stdlib_module_names", None)                    # Python 3.10 and later
        found = []
        for path in shipped_python():
            for module, line in imports_of(path):
                top = module.split(".")[0]
                if stdlib is not None and top not in stdlib and top != "fdd_utils" and top not in THIRD_PARTY:
                    found.append(f"{path.relative_to(ROOT)}:{line} imports {module}, which is neither this product nor in requirements.txt")
        self.assertEqual(found, [])
        self.assertGreater(len(shipped_python()), 85)

    def test_what_is_imported_is_what_requirements_txt_installs(self):
        wanted = set()
        for line in (ROOT / "fdd_utils" / "requirements.txt").read_text(encoding="utf-8").splitlines():
            name = re.split(r"[<>=!~;\s\[]", line.strip(), maxsplit=1)[0]
            if name and not line.strip().startswith("#"):
                wanted.add(name.lower())
        by_import = {"pptx": "python-pptx", "yaml": "pyyaml", "PIL": "pillow"}
        self.assertEqual(wanted, {by_import.get(name, name).lower() for name in THIRD_PARTY})
        used = {module.split(".")[0] for path in shipped_python() for module, _ in imports_of(path)} & THIRD_PARTY
        self.assertEqual(used, THIRD_PARTY)                                  # nothing is asked for that the code does not import

    def test_no_relative_import_climbs_out_of_the_package(self):
        package = ROOT / "fdd_utils"
        climbed = []
        for path in shipped_python():
            if package not in path.parents:
                continue
            depth = len(path.relative_to(package).parts)                     # ui/page.py -> 2: one dot is ui/, two dots is fdd_utils/
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.ImportFrom) and node.level > depth:
                    climbed.append(f"{path.relative_to(ROOT)}:{node.lineno}")
        self.assertEqual(climbed, [])

    def test_a_provider_is_called_from_one_place_and_the_model_is_asked_from_one_place(self):
        sdk, asked, built, changes_path, asks_git = [], [], [], [], []
        for path in shipped_python():
            name = path.relative_to(ROOT).as_posix()
            if not name.startswith("fdd_utils/"):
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
        self.assertEqual(sdk, ["fdd_utils/ai/client.py"])                  # the provider's SDK: one call site, counted by offline.py
        self.assertEqual(asked, ["fdd_utils/runtime/loop.py"])             # the model is asked by the one loop, whoever the caller is
        self.assertEqual(built, ["fdd_utils/ai/client.py"])
        self.assertEqual(changes_path, [])                                   # the package never adds a folder to the import path
        self.assertEqual(asks_git, [])                                       # and never asks git: the product is a folder with none in it
        client = (ROOT / "fdd_utils" / "ai" / "client.py").read_text(encoding="utf-8")
        send = client[client.index("    def _send("):]
        self.assertLess(send.index("_offline.note_attempt("), send.index("chat.completions.create"))        # counted before it is called

    def test_private_files_are_kept_out_of_version_control(self):
        private = ["fdd_utils/config.yml", "fdd_utils/template.pptx", "fdd_utils/data/sessions/x/session.json", "fdd_utils/data/logs/usage.jsonl",
                   "fdd_utils/data/output/review-x.txt", "fdd_utils/data/note.md", "fdd_utils/a_note_of_mine.md", "dist/x.zip", "zz_fdd_utils.zip"]
        try:
            asked = subprocess.run(["git", "check-ignore", "--no-index", *private, "fdd_utils/docs/LIMITS.md", "fdd_utils/playbooks/layout.md", "fdd_utils/requirements.txt",
                                    "fdd_utils/files.json"], cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8")
        except OSError:
            self.skipTest("no git here")
        if asked.returncode == 128:
            self.skipTest("not a checkout")
        self.assertEqual(asked.stdout.split(), private)


class TheListOfFiles(unittest.TestCase):
    """fdd_utils/files.json: by it a machine where one copy was laid over another tells what the older one left there."""

    def test_the_list_names_the_files_that_are_there(self):
        listed = json.loads((ROOT / "fdd_utils" / "files.json").read_text(encoding="utf-8"))
        self.assertEqual(listed, make_package.code_files(), "after a file of the package was added or taken away: python make_package.py --record")
        self.assertFalse([name for name in listed if name.split("/")[0] in ("data", "docs", "logs", "output") or name == "config.yml"])


class TheDocuments(unittest.TestCase):
    """The pages written from the code say what the code says now, and the commands they give exist."""

    def test_the_tools_page_is_the_registry(self):
        from fdd_utils import cli
        page = (ROOT / "fdd_utils" / "docs" / "TOOLS.md").read_text(encoding="utf-8")
        block = page.split("<!-- tools:begin -->", 1)[1].split("<!-- tools:end -->", 1)[0].strip().splitlines()
        self.assertEqual(block, "\n".join(cli.tool_lines(markdown=True)).strip().splitlines(),
                         "fdd_utils/docs/TOOLS.md is behind the registry: python -m fdd_utils tools --markdown, between the two markers")

    def test_the_trace_page_is_the_run_the_code_makes_now(self):
        """The calls of docs/TRACE.md, in order, are those of a fresh run. What a call answered is not compared (a fill percentage can differ
        by machine): only what was called, and how the run ended."""
        import re
        from tests import show_trace
        page = (ROOT / "fdd_utils" / "docs" / "TRACE.md").read_text(encoding="utf-8")
        seen = show_trace.run()
        now = [(str(call["n"]), call["tool"]) for turn in seen["turns"] for call in turn["calls"]]
        self.assertEqual(re.findall(r"^   #(\d+)\s+(\w+)\(", page, flags=re.M), now, "fdd_utils/docs/TRACE.md is behind: python -m tests.show_trace --markdown > fdd_utils/docs/TRACE.md")
        self.assertIn(f"delivery decided by Python: {seen['delivery']}", page)
        self.assertEqual(seen["provider"]["sent"], 0)

    def test_the_number_of_tools_the_pages_quote_is_the_registrys(self):
        from fdd_utils.tools import build_registry
        tools = len(build_registry().tools)
        self.assertIn(f"the {tools} tools the agent calls", (ROOT / "README.md").read_text(encoding="utf-8"))
        self.assertEqual((ROOT / "fdd_utils" / "docs" / "TOOLS.md").read_text(encoding="utf-8").count("\n### `"), tools)

    def test_every_command_the_pages_give_is_one_the_command_line_has(self):
        import contextlib
        import io
        import re
        from fdd_utils import cli
        named = set()
        for path in [ROOT / "README.md"] + sorted((ROOT / "fdd_utils" / "docs").glob("*.md")):
            named |= set(re.findall(r"python -m fdd_utils ([a-z][a-z-]*)", path.read_text(encoding="utf-8")))
        self.assertTrue({"check", "demo", "run", "review", "export"} <= named, named)
        for name in sorted(named):
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as stop:
                cli.build_parser().parse_args([name, "--help"])
            self.assertEqual(stop.exception.code, 0, f"the pages give `python -m fdd_utils {name}`, which the command line does not have")
        for module in ("fdd_utils.inspect_pptx", "tests.show_trace"):                         # the two `python -m` lines the pages give
            self.assertTrue((ROOT / (module.replace(".", "/") + ".py")).exists(), module)


class ThePacker(unittest.TestCase):
    """What the packer lets through."""

    def test_the_list_is_what_ships_and_none_of_it_is_private(self):
        paths = shipped()
        names = [p.relative_to(ROOT).as_posix() for p in paths]
        self.assertEqual(make_package.refused(paths), [])
        self.assertEqual({name.split("/")[0] for name in names}, {"fdd_app.py", "fdd_utils"})        # a folder and a file: what the owner puts on a machine
        for needed in ("requirements.txt", "config.example.yml", "mappings.yml", "files.json", "inspect_pptx.py", "__main__.py", "docs/LIMITS.md", "playbooks/layout.md"):
            self.assertIn(f"fdd_utils/{needed}", names)
        for name in names:
            parts = name.split("/")
            self.assertNotIn("data", parts, name)
            self.assertNotIn(parts[-1], ("config.yml", "template.pptx", "session.json", "events.jsonl", "usage.jsonl"), name)
            self.assertIn(Path(name).suffix, (".py", ".yml", ".md", ".json", ".txt"), name)

    def test_a_private_file_put_among_them_stops_the_build(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "fdd_utils").mkdir()
            fine = root / "fdd_utils" / "ok.py"
            fine.write_text("x = 1\n", encoding="utf-8")
            key = root / "fdd_utils" / "settings.yml"
            key.write_text("dashscope:\n  api_key: " + "sk-" + "a1B2c3D4" * 4 + "\n", encoding="utf-8")
            example = root / "fdd_utils" / "example.yml"
            example.write_text('dashscope:\n  api_key: ""\nlocal:\n  api_key: "not-needed"\n', encoding="utf-8")
            others = []
            for name in ("fdd_utils/config.yml", "fdd_utils/template.pptx", "fdd_utils/data/sessions/kept.json", "fdd_utils/book.xlsx", "fdd_utils/run.jsonl",
                         "fdd_utils/docs/photo.png"):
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
        self.assertEqual(sorted(refused), sorted(["fdd_utils/config.yml", "fdd_utils/template.pptx", "fdd_utils/data/sessions/kept.json", "fdd_utils/book.xlsx",
                                                  "fdd_utils/run.jsonl", "fdd_utils/docs/photo.png", "fdd_utils/settings.yml"]))
        self.assertIn("credential", refused["fdd_utils/settings.yml"])


class TheTwoScriptsBesideTheProduct(unittest.TestCase):
    """make_deploy_package.py and clean_up.py, each copied into a made-up folder and run there as a person runs it."""

    def setUp(self) -> None:
        self.base = Path(tempfile.mkdtemp(prefix="fdd-agent-folder-")).resolve()
        self.addCleanup(shutil.rmtree, self.base, True)
        self.home = self.base / "tool"

    def put(self, *names: str) -> None:
        for name in names:
            path = self.home / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(name, encoding="utf-8")

    def run_it(self, script: str, answer: str = "") -> Tuple[int, str]:
        shutil.copy(str(ROOT / script), str(self.home / script))
        done = subprocess.run([sys.executable, script], cwd=str(self.home), input=answer, capture_output=True, text=True, encoding="utf-8", errors="replace",
                              env=dict(os.environ, PYTHONIOENCODING="utf-8", PIP_NO_INDEX="1", PIP_FIND_LINKS=str(self.base / "wheels"), PIP_CONFIG_FILE=os.devnull))
        return done.returncode, done.stdout + done.stderr

    def files(self, folder: Path) -> List[str]:
        return sorted(p.relative_to(folder).as_posix() for p in folder.rglob("*") if p.is_file())

    def test_a_servers_zip_has_the_settings_and_the_template_and_no_report(self):
        self.put("fdd_app.py", "fdd_utils/cli.py", "fdd_utils/docs/LIMITS.md", "fdd_utils/config.yml", "fdd_utils/data/sessions/a/session.json", "fdd_utils/data/logs/x.txt",
                 "fdd_utils/logs/run/data.yml", "fdd_utils/output/deck.pptx", "fdd_utils/book.xlsx", "fdd_utils/__pycache__/cli.pyc", "fdd_utils/pptx/data.py", "book.xlsx")
        code, said = self.run_it("make_deploy_package.py")
        self.assertEqual((code, (self.home / "fdd_deploy.zip").exists()), (1, False), said)     # no template: the server's decks would be drawn on a stand-in
        self.assertIn("template.pptx not found", said)
        self.put("fdd_utils/template.pptx")
        code, said = self.run_it("make_deploy_package.py")
        self.assertEqual(code, 0, said)
        with zipfile.ZipFile(self.home / "fdd_deploy.zip") as archive:
            self.assertEqual(sorted(archive.namelist()), ["fdd_app.py", "fdd_utils/cli.py", "fdd_utils/config.yml", "fdd_utils/docs/LIMITS.md", "fdd_utils/pptx/data.py", "fdd_utils/template.pptx"])
        self.assertIn("WITHOUT lxml", said)                                   # no pip index in this test, as behind a firewall: the zip is made all the same

    def test_a_servers_zip_brings_an_lxml_for_each_python_the_server_may_have(self):
        import make_deploy_package
        self.put("fdd_app.py", "fdd_utils/config.yml", "fdd_utils/template.pptx")
        (self.base / "wheels").mkdir()
        tags = ["cp" + version.replace(".", "") for version in make_deploy_package.PYTHONS]
        name, version = make_deploy_package.LXML.split("==")
        for tag in tags:                                                      # made-up wheels, as pip wants them
            with zipfile.ZipFile(self.base / "wheels" / f"{name}-{version}-{tag}-{tag}-win_amd64.whl", "w") as wheel:
                wheel.writestr("lxml/__init__.py", "")
                wheel.writestr(f"lxml/etree.{tag}-win_amd64.pyd", tag)
                wheel.writestr(f"{name}-{version}.dist-info/METADATA", f"Metadata-Version: 2.1\nName: {name}\nVersion: {version}\n")
                wheel.writestr(f"{name}-{version}.dist-info/WHEEL", f"Wheel-Version: 1.0\nRoot-Is-Purelib: false\nTag: {tag}-{tag}-win_amd64\n")
        code, said = self.run_it("make_deploy_package.py")
        self.assertEqual(code, 0, said)
        with zipfile.ZipFile(self.home / "fdd_deploy.zip") as archive:
            held = archive.namelist()
        self.assertEqual(len(held), len(set(held)))
        self.assertEqual(sorted(n for n in held if n.endswith(".pyd")), sorted(f"fdd_utils/data/packages/lxml/etree.{tag}-win_amd64.pyd" for tag in tags), said)
        self.assertIn("fdd_utils/data/packages/lxml/__init__.py", held)

    def test_a_folder_is_cleaned_of_old_code_and_loses_nothing_else(self):
        product = ["fdd_app.py", "fdd_utils/cli.py", "fdd_utils/config.yml", "fdd_utils/data/sessions/a/session.json", "fdd_utils/template.pptx"]
        code_of_old = ["fdd_agent.py", "requirements.txt", ".gitignore", ".github/workflows/gate.yml", "ad-hoc/workbench/probe.py", "tests/test_x.py", "fdd_agentic_v2/fdd_agentic/cli.py"]
        own = ["books/a book.xlsx", "books/notes.txt", "review.md", "deck.pptx", "my_script.py", "ad-hoc/workbench/guide.md", "fdd_agentic_v2/config.yml",
               "fdd_agentic_v2/data/sessions/b/session.json", "zz_fdd_utils/logs/usage.jsonl"]
        self.put(*product, *code_of_old, *own, ".venv/bin/python")
        before = self.files(self.home)
        code, said = self.run_it("clean_up.py", "n\n")
        self.assertEqual((code, self.files(self.home)), (1, sorted(before + ["clean_up.py"])), said)
        (self.home / ".git").mkdir()
        self.assertIn("git checkout", self.run_it("clean_up.py", "y\n")[1])
        (self.home / ".git").rmdir()
        old = self.base / "tool_old"
        old.mkdir()
        (old / "review.md").write_text("an earlier one", encoding="utf-8")
        code, said = self.run_it("clean_up.py", "y\n")
        self.assertEqual(code, 0, said)
        self.assertEqual(self.files(self.home), sorted(product + [".venv/bin/python", "clean_up.py"]))
        self.assertEqual(sorted(p.name for p in self.home.iterdir()), [".venv", "clean_up.py", "fdd_app.py", "fdd_utils"])      # no empty folder stays
        self.assertEqual(self.files(old), sorted([n for n in own if n != "review.md"] + ["review.md", "review (2).md"]))
        self.assertEqual((old / "review.md").read_text(encoding="utf-8"), "an earlier one")
        self.assertIn("Nothing to do", self.run_it("clean_up.py")[1])


class AServerWhoseLxmlDoesNotLoad(unittest.TestCase):
    """2026-12-23: a server's shared folder of packages held an lxml with no compiled part for its Python. The page opened, and called the workbook unreadable."""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="fdd-lxml-"))
        self.addCleanup(shutil.rmtree, self.tmp, True)
        broken = self.tmp / "shared" / "lxml"
        broken.mkdir(parents=True)
        (broken / "__init__.py").write_text("", encoding="utf-8")
        self.env = {**{k: v for k, v in os.environ.items() if k not in _ENV}, "PYTHONPATH": str(self.tmp / "shared"), "PYTHONIOENCODING": "utf-8",
                    "FDD_AGENTIC_DATA": str(self.tmp / "data"), "FDD_AGENTIC_OFFLINE": "1"}

    def _demo(self) -> "subprocess.CompletedProcess[str]":
        return subprocess.run([sys.executable, "-m", "fdd_utils", "demo"], cwd=ROOT, env=self.env, capture_output=True, text=True, encoding="utf-8", timeout=300)

    def test_the_message_is_about_the_machine_and_gives_the_command(self):
        done = self._demo()
        said = done.stdout + done.stderr
        self.assertNotEqual(done.returncode, 0, said)
        self.assertNotIn("Open it in Excel", said)
        self.assertIn("not about the workbook", said)
        self.assertIn(f'-m pip install --upgrade --no-deps --target "{self.tmp / "data" / "packages"}" lxml', said)

    def test_a_copy_in_the_products_own_folder_is_used_and_the_deck_is_made(self):
        import lxml
        own = self.tmp / "data" / "packages" / "lxml"
        own.mkdir(parents=True)
        (own / "__init__.py").write_text(f"__path__ = [{str(Path(lxml.__file__).parent)!r}]\n", encoding="utf-8")   # stands for the one pip puts there
        done = self._demo()
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertTrue(list((self.tmp / "data" / "output").glob("*.pptx")), done.stdout)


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
        self.assertEqual(sorted(p.name for p in self.home.iterdir()), ["fdd_app.py", "fdd_utils"])
        self.assertEqual(inside, sorted(p.relative_to(ROOT).as_posix() for p in shipped()))
        again = self.base / "package" / "again.zip"
        subprocess.run([sys.executable, str(ROOT / "make_package.py"), "--out", str(again)], cwd=str(ROOT), env=self.env(), capture_output=True, check=True)
        with zipfile.ZipFile(self.zip) as a, zipfile.ZipFile(again) as b:    # the same files give the same archive, whatever it is called
            self.assertEqual([(i.filename.split("/", 1)[1], i.CRC, i.date_time) for i in a.infolist()],
                             [(i.filename.split("/", 1)[1], i.CRC, i.date_time) for i in b.infolist()])

    def test_2_the_check_passes_there_and_it_is_that_copy_that_runs(self):
        done = self.run_in_home("-m", "fdd_utils", "check")
        self.assertEqual(done.returncode, 0, self.said(done))
        self.assertIn("check passed", done.stdout)
        self.assertIn(f"product folder {self.home / 'fdd_utils'}", done.stdout)
        self.assertIn("a report may use 200 model calls, 12,000,000 tokens, 60 minutes; one request up to 120,000 tokens, 800,000 in any minute  (config.yml sets none of these)", done.stdout)
        probe = self.drivers / "probe.py"
        probe.write_text(
            "import json, os, sys\n"
            "sys.path.insert(0, os.getcwd())\n"
            "import fdd_utils\n"
            "print(json.dumps({'package': os.path.realpath(fdd_utils.__file__), 'path': sys.path}))\n", encoding="utf-8")
        done = self.run_in_home(str(probe))
        self.assertEqual(done.returncode, 0, self.said(done))
        seen = json.loads(done.stdout.strip().splitlines()[-1])
        self.assertTrue(seen["package"].startswith(os.path.realpath(self.home)), seen["package"])
        self.assertFalse([p for p in seen["path"] if p and os.path.realpath(p) == os.path.realpath(ROOT)])      # nothing on its path leads back here

    def test_2b_files_left_over_from_an_older_copy_are_named_and_are_no_problem(self):
        """2026-12-22, the company's machine: the new files laid over the old folder left three there that the version no longer has. One of them did not
        import any more, `check` called it a problem, and the code it printed was nobody's."""
        clean = self.run_in_home("-m", "fdd_utils", "check")
        code = re.search(r"code (\w{12})", clean.stdout).group(1)
        old = self.home / "fdd_utils" / "sources" / "investigate.py"
        old.write_text("from ..workbook.visibility import filter_visible\n", encoding="utf-8")
        try:
            done = self.run_in_home("-m", "fdd_utils", "check")
        finally:
            old.unlink()
        self.assertEqual(done.returncode, clean.returncode, self.said(done))
        self.assertIn(f"left over      1 file(s) of an earlier version, which nothing here uses. Without them the code is {code}. Delete them:\n  {old}", done.stdout)
        self.assertNotIn("PROBLEM", done.stdout)

    def test_2c_laid_over_the_first_product_it_runs_and_names_what_that_one_left(self):
        """2026-12-23: this package has the name and the place of the first product, whose runs, keys and modules stand in the same folder."""
        clean = self.run_in_home("-m", "fdd_utils", "check")
        code = re.search(r"code (\w{12})", clean.stdout).group(1)
        package = self.home / "fdd_utils"
        left = [package / "agent" / f"module_{n:02d}.py" for n in range(20)]
        others = [package / "config.json", package / "logs" / "old.json", package / "output" / "old.json", package / "data" / "old.json"]
        for path in left + others:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("import nothing_of_that_name\n", encoding="utf-8")
        try:
            done = self.run_in_home("-m", "fdd_utils", "check")
        finally:
            for path in left + others:
                path.unlink()
        self.assertEqual(done.returncode, clean.returncode, self.said(done))
        self.assertIn(f"left over      20 file(s) of an earlier version, which nothing here uses. Without them the code is {code}.", done.stdout)
        self.assertEqual((done.stdout.count("module_"), "and 8 more" in done.stdout, "old.json" in done.stdout, "PROBLEM" in done.stdout), (12, True, False, False))

    def test_3_the_demo_report_is_made_from_the_command_line_then_exported_again_with_no_model(self):
        out = self.base / "cli-out"
        done = self.run_in_home("-m", "fdd_utils", "demo", "--out", str(out), "--quiet")
        self.assertEqual(done.returncode, 0, self.said(done))
        self.assertIn("run ended      submitted", done.stdout)
        self.assertIn("provider requests this process: 0 attempted, 0 sent", done.stdout)
        deck = Path(re.search(r"^deck\s+(.+)$", done.stdout, re.M).group(1).strip())
        session_folder = Path(re.search(r"^session folder\s+(.+)$", done.stdout, re.M).group(1).strip())
        self.assertTrue(session_folder.is_relative_to(self.home / "fdd_utils" / "data" / "sessions"), session_folder)       # made on first use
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
        again = self.run_in_home("-m", "fdd_utils", "export", session_folder.name, "--out", str(out / "again.pptx"))
        self.assertEqual(again.returncode, 0, self.said(again))
        self.assertIn("provider requests this process: 0 attempted, 0 sent", again.stdout)
        second = Path(re.search(r"^deck\s+(.+)$", again.stdout, re.M).group(1).strip())
        self.assertEqual(len(Presentation(str(second)).slides), 4)
        trace = self.run_in_home("-m", "fdd_utils", "trace", session_folder.name)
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
        self.assertTrue(Path(seen["session_folder"]).is_relative_to(self.home / "fdd_utils" / "data" / "sessions"), seen["session_folder"])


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
from fdd_utils import paths
from fdd_utils.demo.databook import build_demo_databook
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
from fdd_utils import product
from fdd_utils.ui import runner
runner._RUNS.clear()
at = AppTest.from_file(APP, default_timeout=600)
at.query_params["report"] = product.page_key(session)
draw(at)
at.button(key="make_deck").click()
draw(at)
exceptions += [str(e.value)[:400] for e in at.exception]
opened = at.session_state["report"]

import fdd_utils
from fdd_utils import offline
print(json.dumps(dict(first, reopened=opened.id, runs_after_reopen=len(opened.runs), second_deck_status=at.session_state["deck"]["status"],
                      exceptions=exceptions, provider=offline.totals(),
                      package=os.path.realpath(fdd_utils.__file__))))
'''


if __name__ == "__main__":
    unittest.main()
