#!/usr/bin/env python3
"""What goes on the server, in one zip: fdd_app.py and fdd_utils/ with this machine's config.yml and template.pptx.

    python make_deploy_package.py        # -> fdd_deploy.zip, written anew each time

The zip carries the API key: it goes to the server and nowhere else (make_package.py makes the one with nothing private in it). fdd_utils/data/ is left
out, with the reports, workbooks and logs of this machine; the server keeps its own. So is any other workbook or deck that lies in the folder.

It also carries an lxml for Windows (fdd_utils/own_packages.py says why), so that nothing has to be installed on the server for it."""
from __future__ import annotations

import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SUFFIXES = (".py", ".yml", ".md", ".json", ".txt")
NEEDED = ("config.yml", "template.pptx")
#: config.json, logs/ and output/ are the ones of the product before 2.0
NOT_SENT = ("data", "logs", "output", "config.json")
#: one version for all: its wheels then differ only in the compiled files, which carry the Python in their names and so lie side by side in one folder
LXML, PYTHONS = "lxml==6.1.3", ("3.9", "3.10", "3.11", "3.12", "3.13", "3.14")


def add_lxml(archive: zipfile.ZipFile) -> str:
    """lxml for every Python the server may have, into fdd_utils/data/packages/. What could not be had is said, and stops nothing."""
    with tempfile.TemporaryDirectory() as folder:
        asked = [subprocess.Popen([sys.executable, "-m", "pip", "download", "-q", LXML, "--no-deps", "--only-binary=:all:", "--platform", "win_amd64", "--python-version", version,
                                   "-d", folder], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL) for version in PYTHONS]
        got = [version for version, one in zip(PYTHONS, asked) if one.wait() == 0]
        held = set()
        for wheel in sorted(Path(folder).glob("*.whl")):
            with zipfile.ZipFile(wheel) as inside:
                for name in inside.namelist():
                    if name not in held and not name.endswith("/"):
                        held.add(name)
                        archive.writestr("fdd_utils/data/packages/" + name, inside.read(name), zipfile.ZIP_DEFLATED)
    return f"with lxml for Python {', '.join(got)} on Windows" if got else "WITHOUT lxml: pip could not download it here. A server whose own lxml does not load will say so"


def main() -> int:
    base, out = ROOT / "fdd_utils", ROOT / "fdd_deploy.zip"
    missing = [name for name in NEEDED if not (base / name).is_file()]
    if missing:
        print(f"NOT PACKAGED: {' and '.join(missing)} not found in {base}, and the server cannot make a report without")
        return 1
    files = [ROOT / "fdd_app.py", base / "template.pptx"]
    files += [path for path in sorted(base.rglob("*")) if path.is_file() and path.suffix in SUFFIXES and "__pycache__" not in path.parts
              and path.relative_to(base).parts[0] not in NOT_SENT]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in files:
            archive.write(path, path.relative_to(ROOT).as_posix())
        lxml = add_lxml(archive)
    print(f"{out}: {len(files)} files, {out.stat().st_size / 1e6:.1f} MB, with config.yml (the API key) and template.pptx")
    print(lxml)
    return 0


if __name__ == "__main__":
    sys.exit(main())
