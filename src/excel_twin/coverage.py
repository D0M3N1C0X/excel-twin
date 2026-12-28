"""
Which formulas a Reconciliation sheet actually checks.

A reconciliation row checks one cell, and through it every formula that cell depends on. Formulas that no row
reaches are never compared with Python: an error in them passes the check unless it ends in a formula error.
``coverage`` follows the references back from every checked cell and reports how many formulas it reached.

References are read from the formula text: cells, ranges, whole columns or rows, and other sheets. A range counts every
formula inside it as a precedent, even when INDEX or a condition reads only part of it, so the figure is an upper
bound. With the workbook at hand (``coverage_of_file``), defined names, tables (``Sales[Amount]``), runs of sheets
(``Jan:Mar!B3``) and the cells an array formula fills are followed too, and so are OFFSET and INDIRECT when the values
last saved are enough to work out where they point (``follow``); the formulas for which they are not are listed.
"""
from bisect import bisect_left, bisect_right
from collections import deque
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from pathlib import Path

from ._cells import BOOLEAN as BOOLEAN  # kept here for code that imports these from coverage
from .follow import NAME, Follower
from .reconcile import DEFAULT, Layout
from .refs import MAX_COL as MAX_COL
from .refs import MAX_ROW as MAX_ROW
from .refs import REFERENCE as REFERENCE
from .refs import Area as Area
from .refs import area, found, mask, split
from .refs import column_letters as column_letters
from .refs import column_number as column_number
from .workbook import Workbook, read

# Formula text keyed like Values: (SHEET NAME IN UPPER CASE, "A1") -> "=..."
Formulas = Mapping[tuple[str, str], str]

# Defined names: "NAME" for a name of the whole workbook, "SHEET!NAME" for one local to a sheet, both in upper case.
Names = Mapping[str, list["Area"]]


def references(formula: str, sheet: str, names: Names | None = None) -> list[Area]:
    """Every cell or range a formula names, on ``sheet`` unless it names another; with ``names``, also the areas of
    every defined name it uses (a name local to ``sheet`` first)."""
    out: list[Area] = []
    if names:
        for m in NAME.finditer(mask(formula)):
            n = m["name"].upper()
            out.extend(names.get(f"{sheet.upper()}!{n}") or names.get(n) or ())
    out.extend(a for m in found(formula) if (a := area(m, sheet)) is not None)
    return out


def names_from_file(path: Path) -> dict[str, list[Area]]:
    """The workbook's defined names that point at cells, each with everything it stands for. Names Excel keeps for
    itself (print areas, filters) and names that are not references (a constant, a formula) are left out."""
    return names_of(read(path))


def names_of(book: Workbook) -> dict[str, list[Area]]:
    follower = Follower(book)
    out: dict[str, list[Area]] = {}
    for key in book.names:
        sheet, _, name = key.rpartition("!")
        areas = follower.reads(f"={name}", (sheet, "A1")).areas
        if areas:
            out[key] = areas
    return out


def formulas_from_file(path: Path) -> dict[tuple[str, str], str]:
    """Every formula in a workbook, as written (not calculated); array formulas included."""
    return read(path).formulas


class _Index:
    """Formula cells by sheet and column, with sorted rows, so a range finds its formulas without expanding."""

    def __init__(self, cells: Iterable[tuple[str, str]], spills: Mapping[tuple[str, str], str]) -> None:
        cols: dict[tuple[str, int], list[int]] = {}
        for sheet, ref in cells:
            c, r = split(ref)
            cols.setdefault((sheet, c), []).append(r)
        self.cols = {k: sorted(v) for k, v in cols.items()}
        self.by_sheet: dict[str, list[int]] = {}
        for sheet, c in self.cols:
            self.by_sheet.setdefault(sheet, []).append(c)
        # an array formula sits in one cell and fills others: reading any of them reads the formula
        self.spills: dict[str, list[tuple[Area, str]]] = {}
        for (sheet, ref), last in spills.items():
            self.spills.setdefault(sheet, []).append((Area(sheet, *split(ref), *split(last)), ref))

    def inside(self, area: Area) -> Iterable[tuple[str, str]]:
        for c in self.by_sheet.get(area.sheet, ()):
            if area.col1 <= c <= area.col2:
                rows = self.cols[(area.sheet, c)]
                letters = column_letters(c)
                for r in rows[bisect_left(rows, area.row1):bisect_right(rows, area.row2)]:
                    yield area.sheet, f"{letters}{r}"
        for s, ref in self.spills.get(area.sheet, ()):
            if s.col1 <= area.col2 and area.col1 <= s.col2 and s.row1 <= area.row2 and area.row1 <= s.row2:
                yield area.sheet, ref


@dataclass
class Coverage:
    formulas: int                                  # formula cells outside the Reconciliation sheet
    covered: set[tuple[str, str]] = field(default_factory=set)
    by_sheet: dict[str, tuple[int, int]] = field(default_factory=dict)   # sheet -> (covered, formulas)
    #: formulas a check reaches whose own references could not be followed to the end (OFFSET, INDIRECT)
    unfollowed: list[tuple[str, str]] = field(default_factory=list)

    @property
    def share(self) -> float:
        return len(self.covered) / self.formulas if self.formulas else 0.0

    def print(self) -> None:
        print(f"formulas reached by the reconciliation: {len(self.covered)} of {self.formulas} ({self.share:.1%})")
        for sheet, (c, n) in self.by_sheet.items():
            print(f"  {sheet}: {c} of {n}")
        if self.unfollowed:
            n = len(self.unfollowed)
            sheet, ref = self.unfollowed[0]
            print(f"{n} of them point{'s' if n == 1 else ''} at cells only a calculation can name (OFFSET, INDIRECT), "
                  f"so what {'it reads' if n == 1 else 'they read'} may be missing above: {sheet}!{ref}"
                  + (" and others" if n > 1 else ""))


def coverage(formulas: Formulas, layout: Layout = DEFAULT, names: Names | None = None,
             book: Workbook | None = None) -> Coverage:
    """The formula cells that some reconciliation row depends on, directly or through other formulas.

    The rows are those from ``first_row`` down whose workbook column holds a formula. With ``book`` (``workbook.read``)
    names, tables, runs of sheets, OFFSET and INDIRECT are followed too; ``coverage_of_file`` passes it."""
    rec, col = layout.sheet.upper(), layout.workbook_col
    rows = sorted(int(ref[len(col):]) for (s, ref) in formulas
                  if s == rec and ref.startswith(col) and ref[len(col):].isdigit()
                  and int(ref[len(col):]) >= layout.first_row)
    model = [k for k in formulas if k[0] != rec]
    index = _Index(model, {k: last for k, last in book.spills.items() if k in formulas and k[0] != rec} if book else {})
    follower = Follower(book) if book else None
    seen: set[tuple[str, str]] = set()
    queue: deque[tuple[str, str]] = deque()

    unfollowed: list[tuple[str, str]] = []
    done: set[Area] = set()                      # copied formulas read the same table or column again and again

    def visit(cell: tuple[str, str]) -> None:
        if follower:
            reads = follower.reads(formulas[cell], cell)
            areas = reads.areas
            if not reads.complete:
                unfollowed.append(cell)
        else:
            areas = references(formulas[cell], cell[0], names)
        for a in areas:
            if a in done:
                continue
            done.add(a)
            for key in index.inside(a):
                if key not in seen:
                    seen.add(key)
                    queue.append(key)

    for row in rows:
        visit((rec, f"{col}{row}"))
    while queue:
        visit(queue.popleft())
    by_sheet: dict[str, tuple[int, int]] = {}
    for key in model:
        c, n = by_sheet.get(key[0], (0, 0))
        by_sheet[key[0]] = (c + (key in seen), n + 1)
    return Coverage(formulas=len(model), covered=seen, by_sheet=by_sheet, unfollowed=unfollowed)


def coverage_of_file(path: Path, layout: Layout = DEFAULT) -> Coverage:
    """``coverage`` of a saved workbook, following everything the file itself can resolve."""
    book = read(path)
    return coverage(book.formulas, layout, book=book)
