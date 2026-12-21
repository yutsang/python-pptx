"""The path patches applied to the copied modules, once (development tool). Each is an exact text replacement that must match, so a second run changes nothing and says so."""
from pathlib import Path

V2 = Path(__file__).resolve().parents[1]
PATCHES = [
    ("fdd_agentic/financial_common.py",
     'def package_file_path(filename: str) -> str:\n    return os.path.join(os.path.dirname(__file__), filename)\n',
     'def package_file_path(filename: str) -> str:\n'
     '    """A file of this product by the name the copied modules ask for. config.yml, template.pptx, logs and output are the product\'s own locations\n'
     '    (paths.py); everything else is a data file inside the package. The first product kept all of them inside its package folder."""\n'
     '    from . import paths\n'
     '    return paths.routed(filename)\n'),
    ("fdd_agentic/usage_ledger.py",
     'LOG_DIR = Path(__file__).resolve().parent / "logs"\nUSAGE_PATH = LOG_DIR / "usage.jsonl"\nACTIVITY_PATH = LOG_DIR / "activity.jsonl"\n',
     'from . import paths as _paths\n\n\n'
     'class _Located:\n'
     '    """A path that is worked out when it is used: the product\'s data folder can be moved by an environment variable (paths.py), and a constant\n'
     '    fixed at import would keep writing to wherever it pointed when the module was first loaded."""\n\n'
     '    def __init__(self, name: str = ""):\n'
     '        self._name = name\n\n'
     '    def _path(self) -> Path:\n'
     '        return _paths.logs_dir() / self._name if self._name else _paths.logs_dir()\n\n'
     '    def __fspath__(self) -> str:\n'
     '        return str(self._path())\n\n'
     '    def __str__(self) -> str:\n'
     '        return str(self._path())\n\n'
     '    def __getattr__(self, item: str):\n'
     '        return getattr(self._path(), item)\n\n\n'
     'LOG_DIR = _Located()\nUSAGE_PATH = _Located("usage.jsonl")\nACTIVITY_PATH = _Located("activity.jsonl")\n'),
    ("fdd_agentic/run_identity.py",
     'REPO_ROOT = Path(__file__).resolve().parent.parent\n',
     'from . import paths as _paths\n\nREPO_ROOT = _paths.home()\n'),
    ("fdd_agentic/run_identity.py",
     '        "config_sha256": file_sha256(str(REPO_ROOT / "fdd_agentic" / "config.yml")),\n        "template_sha256": file_sha256(str(REPO_ROOT / "fdd_agentic" / "template.pptx")),\n',
     '        "config_sha256": file_sha256(str(_paths.config_path())),\n        "template_sha256": file_sha256(str(_paths.template_path())),\n'),
    ("fdd_agentic/run_identity.py",
     'def resolve_run_folder(run: str, log_dir: str = "fdd_agentic/logs") -> Optional[str]:\n',
     'def resolve_run_folder(run: str, log_dir: Optional[str] = None) -> Optional[str]:\n    log_dir = log_dir or str(_paths.logs_dir())\n'),
    ("fdd_agentic/text_metrics.py",
     '    template_path = os.path.join(os.path.dirname(__file__), "template.pptx")\n',
     '    from . import paths as _paths\n    template_path = str(_paths.template_path())\n'),
    ("fdd_agentic/workbook/reconcile.py",
     "    mappings_file: str = 'fdd_agentic/mappings.yml',\n",
     "    mappings_file: Optional[str] = None,        # None = the package's own mappings.yml (the first product's default was a path relative to where it was started)\n"),
    ("fdd_agentic/delivery.py",
     '    try:\n        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))\n        out = subprocess.run(["git", "-C", root, "rev-parse", "--short", "HEAD"], capture_output=True, text=True, timeout=5)\n        return out.stdout.strip() or "unknown"\n    except Exception:\n        return "unknown"\n',
     '    # this product is delivered as a folder with no git in it, so what identifies the code is the fingerprint of the package\'s own files\n    try:\n        from .version import code_fingerprint\n        return code_fingerprint()\n    except Exception:\n        return "unknown"\n'),
]

changed = 0
for name, old, new in PATCHES:
    path = V2 / name
    text = path.read_text(encoding="utf-8")
    if new in text:
        continue
    if old not in text:
        raise SystemExit(f"{name}: the text to replace was not found:\n{old}")
    path.write_text(text.replace(old, new, 1), encoding="utf-8")
    changed += 1
print(f"{changed} of {len(PATCHES)} patches applied")
