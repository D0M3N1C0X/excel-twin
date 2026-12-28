"""
References inside a formula's text: finding them, moving them, and writing them relative to the cell they are in.

A formula is read once, left to right, as a run of tokens: texts in quotes, references (with their sheet), and
brackets. What is in quotes or in brackets is never a reference, however much it looks like one: ``Sales[Q1]`` is a
column of a table, not the cell Q1. web/engine.js uses the same expressions.
"""
from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass
from functools import cache

MAX_ROW = 1_048_576
MAX_COL = 16_384

_CELL = r"\$?[A-Z]{1,3}\$?\d+"
_COL = r"\$?[A-Z]{1,3}"
_ROW = r"\$?[0-9]+"
_NAME = r"[^\W\d][\w.]*"
# A reference, with its sheet when it names one. The look-arounds keep out function names (LOG10() and the
# exponent of a number (1E-9). A sheet name with an accent (Qualità!B3) needs no quotes in Excel. The sheet may carry
# another workbook ([1]Data!B3) or be a run of sheets (Jan:Mar!B3).
_REFERENCE = (
    r"(?<![\w.$'])"
    rf"(?:(?P<sheet>'(?:[^']|'')+'|(?:\[[^\[\]]*\])?{_NAME}(?::{_NAME})?)!)?"
    rf"(?P<a>{_CELL}|{_COL}(?=:)|{_ROW}(?=:\$?[0-9]))(?::(?P<b>{_CELL}|{_COL}|{_ROW}))?"
    r"(?![\w(!])"
)
REFERENCE = re.compile(_REFERENCE)
_STRING = r'"(?:[^"]|"")*"'
# Brackets, one level of nesting deep, as tables write them: Sales[[#Totals],[Q1]]. Inside, ' escapes a character.
_BRACKET = r"\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\]"
_OPAQUE = re.compile(rf"{_STRING}|'(?:[^']|'')+'(?=!)|{_BRACKET}")
TOKEN = re.compile(rf"(?P<text>{_STRING})|{_REFERENCE}|(?P<bracket>{_BRACKET})")
_CORNER = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3})|(\$?)(\d+)")
_ADDRESS = re.compile(r"([A-Z]{1,3})(\d+)")


@cache
def column_number(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


@cache
def column_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split(cell: str) -> tuple[int, int]:
    """"C5" -> (column 3, row 5)."""
    m = _ADDRESS.fullmatch(cell)
    if not m:
        raise ValueError(cell)
    return column_number(m[1]), int(m[2])


def mask(formula: str) -> str:
    """The formula, letter for letter as long, with its texts, its quoted sheet names and what is in its brackets
    blanked: what is left to read are functions, names, numbers and references."""
    if '"' not in formula and "[" not in formula and "'" not in formula:
        return formula
    return _OPAQUE.sub(lambda m: f"{m[0][0]}{' ' * (len(m[0]) - 2)}{m[0][-1]}", formula)


def found(formula: str) -> Iterator[re.Match[str]]:
    """The references of a formula, one match each, with groups ``sheet``, ``a`` and ``b``."""
    for m in TOKEN.finditer(formula):
        a = m["a"]
        # half a range (B in "B:x", 3 in "3:4x") is not a reference
        if a is not None and (m["b"] is not None or not (a[-1].isalpha() or a.lstrip("$").isdigit())):
            yield m


@cache
def _corner(ref: str) -> tuple[int, bool, int, bool]:
    """(column or 0, whether it is fixed by a $, row or 0, whether it is fixed)."""
    m = _CORNER.fullmatch(ref)
    if m is None:  # pragma: no cover - the reference expression only lets valid corners through
        raise ValueError(ref)
    if m[2]:
        return column_number(m[2]), bool(m[1]), int(m[4]), bool(m[3])
    if m[6]:
        return column_number(m[6]), bool(m[5]), 0, False
    return 0, False, int(m[8]), bool(m[7])


def relative(formula: str, col: int, row: int) -> str:
    """The formula as Excel's R1C1 notation writes it: every reference relative to the cell (``R[-1]C[2]``), or
    absolute where it has a $ (``R5C3``). Two cells hold the same copied formula exactly when this text is equal."""
    out: list[str] = []
    at = 0
    for m in found(formula):
        out.append(formula[at:m.start()])
        if m["sheet"]:
            out.append(m["sheet"].upper() + "!")
        out.append(_r1c1(m["a"], col, row))
        if m["b"]:
            out.append(":" + _r1c1(m["b"], col, row))
        at = m.end()
    if not out:
        return formula
    out.append(formula[at:])
    return "".join(out)


def _r1c1(ref: str, col: int, row: int) -> str:
    c, fixed_c, r, fixed_r = _corner(ref)
    text = ""
    if r:
        text = f"R{r}" if fixed_r else f"R[{r - row}]"
    if c:
        text += f"C{c}" if fixed_c else f"C[{c - col}]"
    return text


class Shared:
    """A formula ready to be copied to other cells: Excel stores a block of copies once, and each copy is this one
    moved by the distance between the two cells."""

    def __init__(self, formula: str, cell: str) -> None:
        self.col, self.row = split(cell)
        self.pieces: list[str] = []              # the text around each corner
        self.corners: list[tuple[int, bool, int, bool]] = []
        at = 0
        for m in found(formula):
            for part in ("a", "b"):
                if m[part]:
                    self.pieces.append(formula[at:m.start(part)])
                    self.corners.append(_corner(m[part]))
                    at = m.end(part)
        self.pieces.append(formula[at:])

    def moved(self, cols: int, rows: int) -> str | None:
        """The formula ``cols`` to the right and ``rows`` down; None when a reference would leave the sheet."""
        out: list[str] = []
        for piece, (c, fixed_c, r, fixed_r) in zip(self.pieces, self.corners, strict=False):
            out.append(piece)
            if c:
                if not fixed_c:
                    c += cols
                    if not 1 <= c <= MAX_COL:
                        return None
                out.append(f"${column_letters(c)}" if fixed_c else column_letters(c))
            if r:
                if not fixed_r:
                    r += rows
                    if not 1 <= r <= MAX_ROW:
                        return None
                out.append(f"${r}" if fixed_r else str(r))
        out.append(self.pieces[-1])
        return "".join(out)

    def at(self, cell: str) -> str:
        """The copy in ``cell``. A copy that would point outside the sheet is a lost reference."""
        col, row = split(cell)
        return self.moved(col - self.col, row - self.row) or "=#REF!"


def shift(formula: str, rows: int, cols: int) -> str | None:
    """The formula copied ``rows`` down and ``cols`` right, the way Excel fills it: every reference without a $ moves,
    sheet names and text stay. None when a reference would leave the sheet."""
    return Shared(formula, "A1").moved(cols, rows)


@dataclass(frozen=True)
class Area:
    """A rectangle on one sheet, in column and row numbers, both ends included."""
    sheet: str
    col1: int
    row1: int
    col2: int
    row2: int


def area(m: re.Match[str], sheet: str) -> Area | None:
    """The rectangle a match of ``found`` names, on ``sheet`` unless it names another; None when it is in another
    workbook. A run of sheets comes back as one sheet called "JAN:MAR"."""
    name = m["sheet"]
    if name is None:
        target = sheet
    elif "[" in name:
        return None
    else:
        target = name[1:-1].replace("''", "'") if name[0] == "'" else name
    c1, _, r1, _ = _corner(m["a"])
    if m["b"] is None:
        return Area(target.upper(), c1, r1, c1, r1)
    c2, _, r2, _ = _corner(m["b"])
    c1, r1, c2, r2 = c1 or 1, r1 or 1, c2 or MAX_COL, r2 or MAX_ROW
    return Area(target.upper(), min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))

