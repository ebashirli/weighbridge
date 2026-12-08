r"""Merge daily PDFs that share a name, ignoring the date and page count at the end.

Daily files are named  "<name> - YYYYMMDD - <pages>.pdf".
For every <name> they are joined in date order into
"<name> - <first date>-<last date> - <total pages>.pdf" in the same folder,
and the daily files are moved to its "daily" subfolder.

Running again appends new daily files to the existing merged file and renames it.
A daily file whose name is already in "daily" is a duplicate and is skipped.

Usage:
    uv run merge [FOLDER]
After each folder it asks for the next one; type q (or close the window) to quit.
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
from collections.abc import Callable
from pathlib import Path

import pymupdf

DAILY_DIR = "daily"
DAILY_RE = re.compile(r"^(?P<base>.+) - (?P<date>\d{8}) - (?P<pages>\d+)\.pdf$", re.IGNORECASE)
MERGED_RE = re.compile(r"^(?P<base>.+) - (?P<d1>\d{8})-(?P<d2>\d{8}) - (?P<pages>\d+)\.pdf$", re.IGNORECASE)


def retry(action: Callable[[], object], what: str) -> None:
    """Run a file operation, asking the user to close the file while it is locked."""
    while True:
        try:
            action()
            return
        except PermissionError:
            input(f"Cannot {what} (is it open?). Close it and press Enter... ")


def ask_folder() -> Path | None:
    """Ask until a valid folder is entered; None when the user types q or closes input."""
    while True:
        try:
            raw = input("\nFolder path (q to quit): ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return None
        if raw.lower() in ("q", "quit", "exit"):
            return None
        if not raw:
            continue
        folder = Path(raw.strip('"').strip("'").strip())
        if folder.is_dir():
            return folder
        print(f"Not a folder: {raw}")


def scan(folder: Path) -> tuple[dict[str, list[tuple[str, Path]]], dict[str, list[Path]]]:
    """Daily files and merged files in the folder (not subfolders), grouped by base name."""
    daily: dict[str, list[tuple[str, Path]]] = {}
    merged: dict[str, list[Path]] = {}
    for p in sorted(folder.iterdir()):
        if not p.is_file():
            continue
        if m := DAILY_RE.match(p.name):
            daily.setdefault(m["base"], []).append((m["date"], p))
        elif m := MERGED_RE.match(p.name):
            merged.setdefault(m["base"], []).append(p)
    return daily, merged


def merge_group(folder: Path, base: str, items: list[tuple[str, Path]],
                existing: Path | None) -> tuple[int, int, Path] | None:
    """Merge one group. Returns (files added, total pages, merged path) or None if nothing was done."""
    daily_dir = folder / DAILY_DIR
    first = last = None
    if existing:
        m = MERGED_RE.match(existing.name)
        first, last = m["d1"], m["d2"]

    todo: list[tuple[str, Path]] = []
    for date, path in sorted(items):
        if (daily_dir / path.name).exists():
            print(f"  ! {path.name}: already in \"{DAILY_DIR}\" (duplicate), skipped")
            continue
        if last and date <= last:
            print(f"  ! {path.name}: date is not after {last}, appended at the end (date order broken)")
        todo.append((date, path))
    if not todo:
        return None

    doc = pymupdf.open(existing) if existing else pymupdf.open()
    added = []
    for date, path in todo:
        try:
            with pymupdf.open(path) as src:
                doc.insert_pdf(src)
        except Exception as exc:  # unreadable/corrupt PDF: leave it where it is
            print(f"  ! {path.name}: cannot read ({exc}), skipped")
            continue
        added.append((date, path))
    if not added:
        doc.close()
        return None

    dates = [d for d, _ in added] + [d for d in (first, last) if d]
    pages = doc.page_count
    target = folder / f"{base} - {min(dates)}-{max(dates)} - {pages}.pdf"
    tmp = folder / f"~{base}.merging.pdf"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()

    retry(lambda: os.replace(tmp, target), f"write {target.name}")
    if existing and existing != target:
        retry(existing.unlink, f"remove the old {existing.name}")

    daily_dir.mkdir(exist_ok=True)
    for _, path in added:
        retry(lambda p=path: shutil.move(p, daily_dir / p.name), f"move {path.name} to {DAILY_DIR}")
    return len(added), pages, target


def run(folder: Path) -> None:
    daily, merged = scan(folder)
    if not daily:
        print(f"No daily files (\"<name> - YYYYMMDD - <pages>.pdf\") in {folder}")
        return

    report = []
    for base in sorted(daily):
        print(f"{base}")
        olds = merged.get(base, [])
        if len(olds) > 1:
            print(f"  ! {len(olds)} merged files exist for this name, fix them first; skipped:")
            for p in olds:
                print(f"      {p.name}")
            continue
        result = merge_group(folder, base, daily[base], olds[0] if olds else None)
        if result:
            n, pages, target = result
            print(f"  + {n} file(s) -> {target.name}")
            report.append((base, n, pages))

    print(f"\nDone: {len(report)} merged file(s) in {folder}")
    for base, n, pages in report:
        print(f"  {base}: {n} file(s) added, {pages} pages")


def main(argv: list[str] | None = None) -> None:
    ap = argparse.ArgumentParser(prog="merge", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("folder", nargs="?", help="folder with the daily PDFs")
    args = ap.parse_args(sys.argv[1:] if argv is None else argv)
    folder = Path(args.folder.strip('"')) if args.folder else None
    if folder and not folder.is_dir():
        print(f"Not a folder: {args.folder}")
        folder = None
    try:
        while True:
            folder = folder or ask_folder()
            if folder is None:
                break
            run(folder)
            folder = None
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
