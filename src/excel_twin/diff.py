"""What changed between two versions of a workbook, cell by cell, with the one change no check can see first:
a formula that became a fixed value.

A value pasted over its formula is right on the day it is pasted and wrong at the next refresh. The planted-error
study found that no reconciliation catches it (0 of 88), because the workbook still agrees with the model. Only a
comparison with an earlier version of the file does. ``diff`` reads both files as written (formulas, not results)
and sorts every changed cell:

- ``pasted``: a formula became a constant equal to the value the formula last showed: paste-as-values;
- ``overwritten``: a formula became a different constant, or one whose earlier value is unknown;
- ``cleared``: a formula was deleted, alone or with its whole sheet;
- ``changed``: a formula became another formula;
- ``added``: a formula where there was none;
- ``inputs``: a constant became another constant (an assumption changed, which is often the point).

Rows or columns inserted in the middle of a sheet move every cell below them, so a structural edit shows up as many
changes; the summary says so instead of hiding it.
"""
from __future__ import annotations

import math
import subprocess
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from ._cells import cells, formula, load

KINDS = ("pasted", "overwritten", "cleared", "changed", "added", "inputs")
#: The kinds that fail ``excel-twin diff``: a formula lost.
LOST = ("pasted", "overwritten", "cleared")
_MANY = 50  # this many changed formulas on one sheet suggests inserted rows or columns


@dataclass(frozen=True)
class Cell:
    """What a cell holds as written: a formula (``formula``) or a constant (``value``); ``shown`` is the result the
    spreadsheet last saved for a formula, or None when the file was never calculated."""
    formula: str | None = None
    value: object = None
    shown: object = None


Book = dict[tuple[str, str], Cell]


@dataclass(frozen=True)
class Change:
    kind: str
    sheet: str
    cell: str
    before: str
    after: str


@dataclass
class Diff:
    changes: list[Change] = field(default_factory=list)
    sheets_added: list[str] = field(default_factory=list)
    sheets_removed: list[str] = field(default_factory=list)

    def of(self, *kinds: str) -> list[Change]:
        return [c for c in self.changes if c.kind in kinds]

    @property
    def lost(self) -> list[Change]:
        """Formulas that were pasted over, overwritten or deleted."""
        return self.of(*LOST)

    @property
    def ok(self) -> bool:
        return not self.lost

    def counts(self) -> dict[str, int]:
        n = Counter(c.kind for c in self.changes)
        return {k: n[k] for k in KINDS}

    def shifted_sheets(self) -> list[str]:
        """Sheets where so many formulas changed that rows or columns were probably inserted or deleted."""
        n = Counter(c.sheet for c in self.changes
                    if c.kind in ("changed", *LOST) and c.sheet not in self.sheets_removed)
        return sorted(s for s, k in n.items() if k >= _MANY)

    def print(self, limit: int = 20) -> None:
        for s in self.sheets_added:
            print(f"sheet added: {s}")
        for s in self.sheets_removed:
            print(f"sheet removed: {s}")
        counts = self.counts()
        print("changes: " + ", ".join(f"{k} {v}" for k, v in counts.items()))
        for kind, label in (("pasted", "formula replaced by its own value (pasted as values)"),
                            ("overwritten", "formula replaced by a typed value"),
                            ("cleared", "formula deleted")):
            for c in self.of(kind)[:limit]:
                print(f"::error::{c.sheet}!{c.cell}: {label}: {c.before} -> {c.after}")
            if counts[kind] > limit:
                print(f"  … and {counts[kind] - limit} more")
        for s in self.shifted_sheets():
            print(f"note: {s} has many changed formulas: if rows or columns were inserted there, read its changes "
                  "with care")
        print("no formula was lost" if self.ok else _lost(len(self.lost)))

    def markdown(self, name: str) -> str:
        counts = self.counts()
        head = f"### {'✅' if self.ok else '❌'} {name}: " + (
            "no formula lost" if self.ok else _lost(len(self.lost)))
        lines = [head, "", " · ".join(f"{k} {v}" for k, v in counts.items()), ""]
        if self.lost:
            lines += ["| Cell | Change | Before | After |", "|---|---|---|---|"]
            lines += [f"| {c.sheet}!{c.cell} | {c.kind} | `{_md(c.before)}` | `{_md(c.after)}` |"
                      for c in self.lost[:50]]
        return "\n".join(lines) + "\n"


def _lost(n: int) -> str:
    return f"{n} formula lost" if n == 1 else f"{n} formulas lost"


def _md(s: str) -> str:
    return s.replace("|", "\\|").replace("`", "'")


def read(path: Path) -> Book:
    """Every non-empty cell of a workbook as written, with the saved result of each formula when there is one."""
    out: Book = {}
    wb = load(path, read_only=True)
    shown = load(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            saved = {c.coordinate: c.value for c in cells(shown[ws.title]) if c.value is not None}
            for c in cells(ws):
                if c.value is None:
                    continue
                f = formula(c)
                if f is not None:
                    out[(ws.title, c.coordinate)] = Cell(formula=f, shown=saved.get(c.coordinate))
                elif c.data_type == "f" or hasattr(c.value, "text"):
                    continue                               # an empty formula, as some writers leave: nothing
                else:
                    out[(ws.title, c.coordinate)] = Cell(value=c.value)
    finally:
        wb.close()
        shown.close()
    return out


def _same(a: object, b: object) -> bool:
    if isinstance(a, bool) or isinstance(b, bool):
        return a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
    return a == b


def _text(c: Cell | None) -> str:
    if c is None:
        return "(empty)"
    return c.formula if c.formula is not None else repr(c.value)


def _formulas(book: Book, sheet: str) -> dict[str, str]:
    return {ref: c.formula for (s, ref), c in book.items() if s == sheet and c.formula is not None}


def compare(old: Book, new: Book) -> Diff:
    """The changes between two books read by ``read``. A deleted sheet loses its formulas, one ``cleared`` each,
    unless a sheet that was added holds all of them in the same cells: then it was renamed."""
    d = Diff()
    sheets_old = {s for s, _ in old}
    sheets_new = {s for s, _ in new}
    d.sheets_added = sorted(sheets_new - sheets_old)
    d.sheets_removed = sorted(sheets_old - sheets_new)
    gone = {s: _formulas(old, s) for s in d.sheets_removed}
    arrived = [_formulas(new, s) for s in d.sheets_added]
    renamed = {s for s, f in gone.items() if any(f.items() <= a.items() for a in arrived)}
    for key in sorted(set(old) | set(new), key=_order):
        sheet, ref = key
        a, b = old.get(key), new.get(key)
        if sheet in d.sheets_added or sheet in renamed:
            continue
        if sheet in gone and (a is None or a.formula is None):
            continue                                       # of a deleted sheet, only its formulas are a loss
        if a == b:
            continue
        kind = _kind(a, b)
        if kind:
            d.changes.append(Change(kind, sheet, ref, _text(a), _text(b)))
    return d


def _kind(a: Cell | None, b: Cell | None) -> str | None:
    if a is not None and a.formula is not None:
        if b is None:
            return "cleared"
        if b.formula is None:
            return "pasted" if a.shown is not None and _same(a.shown, b.value) else "overwritten"
        return "changed" if a.formula != b.formula else None
    if b is not None and b.formula is not None:
        return "added"
    if a is None or b is None:
        return "inputs"
    return None if _same(a.value, b.value) else "inputs"


def _order(key: tuple[str, str]) -> tuple[str, int, int]:
    from .coverage import column_number
    sheet, ref = key
    letters = ref.rstrip("0123456789")
    return sheet, int(ref[len(letters):]), column_number(letters)


def diff(old: Path, new: Path) -> Diff:
    """Compare two workbooks."""
    return compare(read(old), read(new))


class NotInRevision(FileNotFoundError):
    """The workbook has no earlier version at that revision: it is new."""


def diff_against_git(path: Path, ref: str = "HEAD") -> Diff:
    """Compare a workbook with its version at a git revision (``HEAD`` by default: the last commit). Raises
    ``NotInRevision`` for a new file, ``ValueError`` for a revision git does not know."""
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(f"{path} does not exist")
    where = path.resolve().parent
    found = subprocess.run(["git", "rev-parse", "--show-toplevel"], cwd=where, capture_output=True, text=True)
    if found.returncode != 0:
        raise ValueError(f"{path} is not in a git repository")
    top = found.stdout.strip()
    known = subprocess.run(["git", "rev-parse", "--verify", "--quiet", f"{ref}^{{commit}}"], cwd=top,
                           capture_output=True)
    if known.returncode != 0 and ref != "HEAD":             # HEAD is unknown only before the first commit
        raise ValueError(f"git does not know the revision {ref!r}: nothing was compared (in CI, fetch it first)")
    rel = path.resolve().relative_to(Path(top).resolve()).as_posix()
    shown = subprocess.run(["git", "show", f"{ref}:{rel}"], cwd=top, capture_output=True)
    if shown.returncode != 0:
        raise NotInRevision(f"{rel} is not in {ref}")
    blob = shown.stdout
    with tempfile.TemporaryDirectory(prefix="excel-twin-") as tmp:
        before = Path(tmp) / path.name
        before.write_bytes(blob)
        return diff(before, path)
