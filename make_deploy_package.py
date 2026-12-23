#!/usr/bin/env python3
"""What goes on the server, in one zip: fdd_app.py and fdd_utils/ with this machine's config.yml and template.pptx.

    python make_deploy_package.py        # -> fdd_deploy.zip, written anew each time

The zip carries the API key: it goes to the server and nowhere else (make_package.py makes the one with nothing private in it). fdd_utils/data/ is left
out, with the reports, workbooks and logs of this machine; the server keeps its own. So is any other workbook or deck that lies in the folder."""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SUFFIXES = (".py", ".yml", ".md", ".json", ".txt")
NEEDED = ("config.yml", "template.pptx")
#: config.json, logs/ and output/ are the ones of the product before 2.0
NOT_SENT = ("data", "logs", "output", "config.json")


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
    print(f"{out}: {len(files)} files, {out.stat().st_size / 1e6:.1f} MB, with config.yml (the API key) and template.pptx")
    return 0


if __name__ == "__main__":
    sys.exit(main())
