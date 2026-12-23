"""
Which formulas a Reconciliation sheet actually checks.

A reconciliation row checks one cell, and through it every formula that cell depends on. Formulas that no row
reaches are never compared with Python: an error in them passes the check unless it ends in a formula error.
``coverage`` follows the references back from every checked cell and reports how many formulas it reached.

References are read from the formula text: cells, ranges, whole columns or rows, and other sheets. A range counts every
formula inside it as a precedent, even when INDEX or a condition reads only part of it, so the figure is an upper
bound. Defined names (``Rate``, ``Model!Revenue``) are followed when the workbook's names are passed in
(``names_from_file``); a name defined through another name is not. INDIRECT, OFFSET and table
references (``Sales[Amount]``) are not followed: their targets are not in the text.
"""
import html
import re
import zipfile
from bisect import bisect_left, bisect_right
from collections import deque
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from pathlib import Path

from ._cells import BOOLEAN as BOOLEAN  # kept here for code that imports it from coverage
from ._cells import cells, check_readable, formula, load
from .reconcile import DEFAULT, Layout

# Formula text keyed like Values: (SHEET NAME IN UPPER CASE, "A1") -> "=..."
Formulas = Mapping[tuple[str, str], str]

_STRING = re.compile(r'"(?:[^"]|"")*"')
_CELL = r"\$?[A-Z]{1,3}\$?\d+"
_COL = r"\$?[A-Z]{1,3}"
_ROW = r"\$?[0-9]+"
# A reference, with its sheet when it names one. The look-arounds keep out function names (LOG10() and the
# exponent of a number (1E-9). A sheet name with an accent (Qualità!B3) needs no quotes in Excel. The same
# expression is in web/engine.js.
REFERENCE = re.compile(
    r"(?<![\w.$'])"
    r"(?:(?P<sheet>'(?:[^']|'')+'|[^\W\d][\w.]*)!)?"
    rf"(?P<a>{_CELL}|{_COL}(?=:)|{_ROW}(?=:\$?[0-9]))(?::(?P<b>{_CELL}|{_COL}|{_ROW}))?"
    r"(?![\w(!])"
)
# A defined name: a bare identifier that is not a function call, a sheet prefix or part of a reference. The same
# expression is in web/engine.js.
NAME = re.compile(r"(?<![\w.$'!\\])([^\W\d]\w*(?:\.\w+)*|\\[\w.]*)(?![\w.(!\[])")
_DEFINED = re.compile(r"<definedName\b([^>]*)>([^<]*)</definedName>")
_PARTS = re.compile(r"\$?([A-Z]{1,3})\$?(\d*)")
MAX_ROW = 1_048_576
MAX_COL = 16_384


def column_number(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def column_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _corner(ref: str, whole: int, whole_col: int = 1) -> tuple[int, int]:
    """Column and row of a corner; ``whole`` stands in for the row of a bare column, ``whole_col`` for the column of
    a bare row."""
    if ref.lstrip("$").isdigit():
        return whole_col, int(ref.lstrip("$"))
    m = _PARTS.fullmatch(ref)
    if not m:  # pragma: no cover - the reference pattern only lets valid corners through
        raise ValueError(ref)
    return column_number(m.group(1)), int(m.group(2)) if m.group(2) else whole


@dataclass(frozen=True)
class Area:
    """A rectangle on one sheet, in column and row numbers, both ends included."""
    sheet: str
    col1: int
    row1: int
    col2: int
    row2: int


# Defined names: "NAME" for a name of the whole workbook, "SHEET!NAME" for one local to a sheet, both in upper case.
Names = Mapping[str, list["Area"]]


def references(formula: str, sheet: str, names: Names | None = None) -> list[Area]:
    """Every cell or range a formula names, on ``sheet`` unless it names another; with ``names``, also the areas of
    every defined name it uses (a name local to ``sheet`` first)."""
    text = _STRING.sub('""', formula)
    out: list[Area] = []
    if names:
        for m in NAME.finditer(text):
            n = m.group(1).upper()
            out.extend(names.get(f"{sheet.upper()}!{n}") or names.get(n) or ())
    for m in REFERENCE.finditer(text):
        name = m.group("sheet")
        if name is None:
            target = sheet
        elif name.startswith("'"):
            target = name[1:-1].replace("''", "'")
        else:
            target = name
        a, b = m.group("a"), m.group("b") or m.group("a")
        if ":" not in m.group(0) and not any(ch.isdigit() for ch in a):
            continue                     # a bare column letter is not a reference
        c1, r1 = _corner(a, 1)
        c2, r2 = _corner(b, MAX_ROW, MAX_COL)
        out.append(Area(target.upper(), min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)))
    return out


def names_from_file(path: Path) -> dict[str, list[Area]]:
    """The workbook's defined names that point at cells, read from xl/workbook.xml. Names Excel keeps for itself
    (print areas, filters) and names that are not references (a constant, a formula) are left out."""
    check_readable(path)
    with zipfile.ZipFile(path) as z:
        names = {n.lower().replace("\\", "/"): n for n in z.namelist()}
        if "xl/workbook.xml" not in names:
            return {}                     # a package laid out another way: openpyxl reports it when it reads cells
        xml = z.read(names["xl/workbook.xml"]).decode("utf-8")
    sheets = [html.unescape(m.group(1)) for m in re.finditer(r'<sheet\b[^>]*?\bname="([^"]*)"', xml)]
    out: dict[str, list[Area]] = {}
    for m in _DEFINED.finditer(xml):
        attrs = m.group(1)
        name = re.search(r'\bname="([^"]*)"', attrs)
        if name is None or name.group(1).startswith("_xlnm."):
            continue
        areas = [a for a in references(html.unescape(m.group(2)), "") if a.sheet]
        if not areas:
            continue
        local = re.search(r'\blocalSheetId="(\d+)"', attrs)
        key = html.unescape(name.group(1)).upper()
        if local is not None and int(local.group(1)) < len(sheets):
            key = f"{sheets[int(local.group(1))].upper()}!{key}"
        out[key] = areas
    return out


def formulas_from_file(path: Path) -> dict[tuple[str, str], str]:
    """Every formula in a workbook, as written (not calculated); array formulas included."""
    wb = load(path, read_only=True)
    out: dict[tuple[str, str], str] = {}
    try:
        for ws in wb.worksheets:
            for cell in cells(ws):
                f = formula(cell)
                if f is not None:
                    out[(ws.title.upper(), cell.coordinate)] = f
    finally:
        wb.close()
    return out


class _Index:
    """Formula cells by sheet and column, with sorted rows, so a range finds its formulas without expanding."""

    def __init__(self, cells: Iterable[tuple[str, str]]) -> None:
        cols: dict[tuple[str, int], list[int]] = {}
        for sheet, ref in cells:
            c, r = _corner(ref, 0)
            cols.setdefault((sheet, c), []).append(r)
        self.cols = {k: sorted(v) for k, v in cols.items()}
        self.by_sheet: dict[str, list[int]] = {}
        for sheet, c in self.cols:
            self.by_sheet.setdefault(sheet, []).append(c)

    def inside(self, area: Area) -> Iterable[tuple[str, str]]:
        for c in self.by_sheet.get(area.sheet, ()):
            if area.col1 <= c <= area.col2:
                rows = self.cols[(area.sheet, c)]
                letters = column_letters(c)
                for r in rows[bisect_left(rows, area.row1):bisect_right(rows, area.row2)]:
                    yield area.sheet, f"{letters}{r}"


@dataclass
class Coverage:
    formulas: int                                  # formula cells outside the Reconciliation sheet
    covered: set[tuple[str, str]] = field(default_factory=set)
    by_sheet: dict[str, tuple[int, int]] = field(default_factory=dict)   # sheet -> (covered, formulas)

    @property
    def share(self) -> float:
        return len(self.covered) / self.formulas if self.formulas else 0.0

    def print(self) -> None:
        print(f"formulas reached by the reconciliation: {len(self.covered)} of {self.formulas} ({self.share:.1%})")
        for sheet, (c, n) in self.by_sheet.items():
            print(f"  {sheet}: {c} of {n}")


def coverage(formulas: Formulas, layout: Layout = DEFAULT, names: Names | None = None) -> Coverage:
    """The formula cells that some reconciliation row depends on, directly or through other formulas.

    The rows are those from ``first_row`` down whose workbook column holds a formula."""
    rec, col = layout.sheet.upper(), layout.workbook_col
    rows = sorted(int(ref[len(col):]) for (s, ref) in formulas
                  if s == rec and ref.startswith(col) and ref[len(col):].isdigit()
                  and int(ref[len(col):]) >= layout.first_row)
    model = [k for k in formulas if k[0] != rec]
    index = _Index(model)
    seen: set[tuple[str, str]] = set()
    queue: deque[tuple[str, str]] = deque()

    def visit(formula: str, sheet: str) -> None:
        for area in references(formula, sheet, names):
            for key in index.inside(area):
                if key not in seen:
                    seen.add(key)
                    queue.append(key)

    for row in rows:
        f = formulas.get((rec, f"{layout.workbook_col}{row}"))
        if f is not None:
            visit(f, rec)
    while queue:
        key = queue.popleft()
        visit(formulas[key], key[0])
    by_sheet: dict[str, tuple[int, int]] = {}
    for key in model:
        c, n = by_sheet.get(key[0], (0, 0))
        by_sheet[key[0]] = (c + (key in seen), n + 1)
    return Coverage(formulas=len(model), covered=seen, by_sheet=by_sheet)
