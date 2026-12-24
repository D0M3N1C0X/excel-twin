"""
A workbook as plain text, one line per cell, so that ``git diff`` can show what changed in a .xlsx.

Git sees an .xlsx as a binary zip and says only "Binary files differ". With a textconv driver it diffs this text
instead::

    Orders!D5  =B5*C5  → 120
    Orders!D6  20

The line of a formula carries its last saved result after the arrow; a constant is the value itself. A value pasted
over its formula therefore shows as ``=B6*C6  → 20`` turning into ``20``. Sheets come in workbook order, cells row by
row. ``setup`` writes the two lines git needs, in the repository the command runs in::

    excel-twin text --setup          # .gitattributes: *.xlsx diff=excel-twin; git config diff.excel-twin.textconv
"""
from __future__ import annotations

import datetime
import subprocess
from collections.abc import Iterator
from pathlib import Path

from .diff import Cell, read

DRIVER = "excel-twin"
PATTERNS = ("*.xlsx", "*.xlsm")


def value(v: object) -> str:
    """A value on one line: 20 rather than 20.0, a date as 2026-01-31, text as written with its line breaks shown."""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
        text = v.isoformat()
        return text[:-9] if text.endswith("T00:00:00") else text
    return str(v).replace("\\", "\\\\").replace("\r", "\\r").replace("\n", "\\n")


def line(sheet: str, ref: str, cell: Cell) -> str:
    if cell.formula is not None:
        shown = "" if cell.shown is None else f"  → {value(cell.shown)}"
        return f"{sheet}!{ref}  {cell.formula}{shown}"
    return f"{sheet}!{ref}  {value(cell.value)}"


def lines(path: Path) -> Iterator[str]:
    for (sheet, ref), cell in read(path).items():
        yield line(sheet, ref, cell)


def write(path: Path) -> str:
    return "".join(f"{x}\n" for x in lines(path))


def setup(root: Path | None = None) -> list[str]:
    """Tell git, in the repository at ``root`` (default: the current one), to diff workbooks as text. Returns what it
    changed, for the command to print."""
    done: list[str] = []
    top = Path(subprocess.run(["git", "rev-parse", "--show-toplevel"], cwd=root, capture_output=True, text=True,
                              check=True).stdout.strip())
    subprocess.run(["git", "config", f"diff.{DRIVER}.textconv", "excel-twin text"], cwd=top, check=True)
    subprocess.run(["git", "config", f"diff.{DRIVER}.cachetextconv", "true"], cwd=top, check=True)
    done.append(f'git config diff.{DRIVER}.textconv "excel-twin text" (this clone only)')
    attributes = top / ".gitattributes"
    have = attributes.read_text(encoding="utf-8").splitlines() if attributes.exists() else []
    missing = [f"{p} diff={DRIVER}" for p in PATTERNS if f"{p} diff={DRIVER}" not in have]
    if missing:
        text = attributes.read_text(encoding="utf-8") if attributes.exists() else ""
        sep = "" if not text or text.endswith("\n") else "\n"
        attributes.write_text(text + sep + "".join(f"{m}\n" for m in missing), encoding="utf-8")
        done.append(f".gitattributes: {', '.join(missing)} (commit it, so every clone diffs workbooks the same way)")
    return done
