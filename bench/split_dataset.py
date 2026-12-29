"""Unpack the Enron spreadsheet archive and split it by owner, before any workbook is opened.

Usage: python -I bench/split_dataset.py D:/unsheet-data/raw/spreadsheets.7z D:/unsheet-data

Owner = the file name up to the first "__". A whole owner goes to one side. Owners are taken in
hash order until the holdout has 30% of the files, so no file content influences the split.
Holdout files are moved to a separate folder that only bench/score_holdout.py may read.
"""

from __future__ import annotations

import hashlib
import shutil
import sys
from collections import Counter
from pathlib import Path

HOLDOUT_SHARE = 0.30
SALT = "unsheet-split-v1"


def owner_of(name: str) -> str:
    return name.split("__", 1)[0].lower()


def owner_rank(owner: str) -> str:
    return hashlib.sha256(f"{SALT}:{owner}".encode()).hexdigest()


def holdout_owners(files_per_owner: Counter[str]) -> set[str]:
    """Walk owners in hash order, taking each one that keeps the holdout at or under 30% of files."""
    limit = HOLDOUT_SHARE * sum(files_per_owner.values())
    chosen: set[str] = set()
    taken = 0
    for owner in sorted(files_per_owner, key=owner_rank):
        if taken + files_per_owner[owner] <= limit:
            chosen.add(owner)
            taken += files_per_owner[owner]
    return chosen


def main() -> None:
    archive, root = Path(sys.argv[1]), Path(sys.argv[2])
    if shutil.disk_usage(root).free < 20 * 2**30:
        raise SystemExit("less than 20 GB free, stopping")
    unpacked = root / "unpacked"
    if not unpacked.exists():
        import py7zr

        with py7zr.SevenZipFile(archive) as z:
            bad = [n for n in z.getnames() if ".." in Path(n).parts or Path(n).is_absolute()]
            if bad:
                raise SystemExit("archive has unsafe paths")
            total = sum(i.uncompressed for i in z.list())
            print(f"uncompressed: {total / 2**30:.2f} GB")
            if total > 20 * 2**30:
                raise SystemExit("archive too large")
        with py7zr.SevenZipFile(archive) as z:
            z.extractall(unpacked)
    found = [p for folder in (unpacked, root / "dev", root / "holdout") for p in folder.rglob("*")]
    files = sorted((p for p in found if p.suffix.lower() == ".xlsx"), key=lambda p: p.name)
    holdout = holdout_owners(Counter(owner_of(p.name) for p in files))
    sides: dict[str, list[str]] = {"dev": [], "holdout": []}
    owners: dict[str, set[str]] = {"dev": set(), "holdout": set()}
    for path in files:
        owner = owner_of(path.name)
        side = "holdout" if owner in holdout else "dev"
        target = root / side / path.name
        target.parent.mkdir(exist_ok=True)
        if target != path:
            if target.exists():
                raise SystemExit("duplicate file name in archive")
            path.rename(target)
        sides[side].append(target.as_posix())
        owners[side].add(owner)
    split = root / "split"
    split.mkdir(exist_ok=True)
    for side, paths in sides.items():
        (split / f"{side}.txt").write_text("\n".join(paths) + "\n", encoding="utf-8")
        print(f"{side}: {len(paths)} files, {len(owners[side])} owners")
    print("other extensions:", dict(Counter(p.suffix.lower() for p in unpacked.rglob("*") if p.is_file())))


if __name__ == "__main__":
    main()
