"""Make the generated files of the web page: unsheet.zip (the source) and sample.xlsx.

    python web/build.py               write them next to index.html
    python web/build.py --site DIR    also copy everything the published page needs to DIR

Building twice from the same source gives the same bytes.
"""

from __future__ import annotations

import argparse
import io
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

WEB = Path(__file__).resolve().parent
ROOT = WEB.parent
WHEN = (2020, 1, 1, 0, 0, 0)
SITE = ("index.html", "style.css", "app.js", "worker.js", "icon.svg", "unsheet.zip", "sample.xlsx")


def packed(files: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as archive:
        for name, data in files.items():
            entry = zipfile.ZipInfo(name, WHEN)
            entry.compress_type = zipfile.ZIP_DEFLATED
            entry.create_system = 3  # the same on every system
            entry.external_attr = 0o644 << 16
            archive.writestr(entry, data)
    return out.getvalue()


def source_zip() -> bytes:
    source = ROOT / "src"
    paths = sorted((source / "unsheet").rglob("*.py"), key=lambda p: p.relative_to(source).as_posix())
    return packed({p.relative_to(source).as_posix(): p.read_bytes().replace(b"\r\n", b"\n") for p in paths})


def sample_xlsx() -> bytes:
    sys.path[:0] = [str(ROOT), str(ROOT / "src")]
    from tests.samples import loan
    from tests.workbooks import build

    with tempfile.TemporaryDirectory() as folder:
        path = build(Path(folder, "sample.xlsx"), loan())
        with zipfile.ZipFile(path) as archive:
            files = {name: archive.read(name) for name in archive.namelist()}
    stamp = "{}-{:02}-{:02}T00:00:00Z".format(*WHEN).encode()
    core = "docProps/core.xml"
    files[core] = re.sub(rb"\d{4}-\d\d-\d\dT[\d:]+Z", stamp, files[core])
    return packed(files)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the web page's generated files.")
    parser.add_argument("--site", type=Path, metavar="DIR", help="also copy the finished page to DIR")
    options = parser.parse_args()
    for name, data in (("unsheet.zip", source_zip()), ("sample.xlsx", sample_xlsx())):
        (WEB / name).write_bytes(data)
        print(f"{name}: {len(data):,} bytes")
    if options.site:
        options.site.mkdir(parents=True, exist_ok=True)
        for name in SITE:
            shutil.copyfile(WEB / name, options.site / name)
        print(f"page copied to {options.site}")


if __name__ == "__main__":
    main()
