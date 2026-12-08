"""Remove the link look from cells that an earlier Note Librarian added to a workbook.

Earlier versions gave a cell the app added to a row (TYPE, CONFIDENCE, REVIEW, or TAGS on
a row that had none) the style of the row's first styled cell. In a JWLManager export that
is the Link cell, so those cells showed blue and underlined; their values were correct.
This writes a repaired copy and leaves the original file untouched:

    python repair_link_styles.py notes.xlsx                    # -> notes-repaired.xlsx
    python repair_link_styles.py notes.xlsx --sheet JWLManager --out fixed.xlsx

Only the app's own columns are changed, and a cell there that really holds a hyperlink
(or a formula) keeps its style.
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import zipfile
from pathlib import Path

from backend.xlsx_io import WorkbookEditor, col_to_idx

# Every column the app writes to (see backend/engine.py).
APP_COLUMNS = ["TITLE", "NOTE", "TAGS", "COLOR", "TYPE", "CONFIDENCE", "REVIEW"]


def repair(src: str, out: str, sheet: str | None = None) -> dict[str, int]:
    """Write a repaired copy of ``src`` to ``out``; return {column name: cells reset}.

    ``out`` is only kept if something was repaired, and is never overwritten."""
    if os.path.exists(out):
        raise FileExistsError(f"{out} already exists - choose another --out.")
    shutil.copyfile(src, out)
    try:
        wb = WorkbookEditor(out, sheet_name=sheet, backup=False)
        names = {letter: name for name, letter in wb.header_map().items() if name in APP_COLUMNS}
        if not names:
            raise ValueError(f"None of {', '.join(APP_COLUMNS)} is a column header in '{wb.sheet_name}'.")
        counts = wb.reset_link_styles(names)
    except BaseException:
        os.remove(out)
        raise
    if not counts:
        os.remove(out)
    return {names[c]: counts[c] for c in sorted(counts, key=col_to_idx)}


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Remove the link look from cells an earlier Note Librarian added. "
        "Writes a repaired copy; the original is not modified."
    )
    ap.add_argument("path", help="a workbook processed by Note Librarian (.xlsx / .xlsm)")
    ap.add_argument("--sheet", help="sheet to repair (default: the first sheet)")
    ap.add_argument("--out", help="where to write the copy (default: <name>-repaired.<ext>)")
    args = ap.parse_args(argv)

    src = Path(args.path)
    out = Path(args.out) if args.out else src.with_name(f"{src.stem}-repaired{src.suffix}")
    try:
        counts = repair(str(src), str(out), args.sheet)
    except (OSError, ValueError, zipfile.BadZipFile) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    if not counts:
        print("Nothing to repair: no cell in the app's columns is styled as a link. No file written.")
        return 0
    detail = ", ".join(f"{name} {n}" for name, n in counts.items())
    print(f"Reset {sum(counts.values())} cells ({detail}). Wrote {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
