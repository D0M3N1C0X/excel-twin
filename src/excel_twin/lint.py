"""
Mistakes a workbook shows by itself, without a Reconciliation sheet.

A model is mostly blocks of copied formulas. A cell that breaks the pattern of its neighbours is where errors hide,
so ``lint`` reads every formula in relative form (R1C1: "three columns to the left" rather than "C5") and looks for:

- ``inconsistent``: a formula that differs from the copied formula above and below it (or left and right);
- ``pasted``: a number typed where the formulas above and below it are the same copied formula;
- ``short_total``: a SUM in a column (or row) of numbers that stops before the cell next to it, leaving rows out;
- ``error``: a cell whose saved value is a formula error (``#REF!``, ``#DIV/0!``, ...). The same error from one copied
  formula is one finding with its ``copies``, and a cell in error only because a cell it reads is counts in
  ``Lint.inherited`` instead;
- ``hardcoded``: a number typed inside a formula (``=B3*1.22``), which no reader sees and nobody updates. It is a note,
  not a mistake: ``Lint.ok`` stays true.

Every rule needs the pattern on both sides of the cell, so the first and last cell of a block (often a total or a
header) are never flagged. A running series (the cell before plus one, a label repeated down) may restart anywhere,
and a form that comes back four times in its line is a pattern of its own. Where the pattern says what the cell
should hold, the finding carries it as ``fix``: the formula of the cell above (or to the left) copied into this one,
or the total with its range run on to the cell before it. The same rules are in web/engine.js, checked in CI against
this module.
"""
from __future__ import annotations

import datetime
import re
from bisect import bisect_left
from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from pathlib import Path

from .coverage import _STRING, REFERENCE, Formulas, column_letters, column_number, formulas_from_file, references
from .evaluate import values_from_saved
from .reconcile import ERRORS

Values = Mapping[tuple[str, str], object]

KINDS = ("inconsistent", "pasted", "short_total", "error", "hardcoded")
MISTAKES = ("inconsistent", "pasted", "short_total", "error")

_ADDRESS = re.compile(r"([A-Z]{1,3})(\d+)")
_PART = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3})|(\$?)(\d+)")
_SHEET_QUOTED = re.compile(r"'(?:[^']|'')+'!")
# A date or a time written in place (DATE(2025,10,1)) is a constant of the calendar, not an assumption to move out.
_CALENDAR = re.compile(r"\b(?:DATE|TIME)\s*\([^()]*\)", re.I)
# A number typed in a formula: not part of a name, a reference, a row range (3:5) or a sheet name.
_NUMBER = re.compile(r"(?<![\w.$:!\]])(\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)(%?)(?![\w.(:!\[])", re.I)
# Numbers that are units or counts, not assumptions: small integers (ROUND(x, 2), INDEX(r, 3), months), percent
# and thousand scales, and calendar lengths.
_PLAIN = {100.0, 1000.0, 7.0, 24.0, 52.0, 60.0, 360.0, 365.0, 3600.0}
_SUMS = re.compile(r"^=\s*(?:SUM|SUBTOTAL\(\s*(?:9|109)\s*,)\s*\(?\s*"
                   r"(?P<a>\$?[A-Z]{1,3}\$?\d+):(?P<b>\$?[A-Z]{1,3}\$?\d+)\s*\)\s*$", re.I)


# A subtotal in the middle of a block (=SUM(B2:B4) between copied rows) differs from its neighbours on purpose.
_SUBTOTAL = re.compile(r"^=\s*(?:SUM|SUBTOTAL|AVERAGE|MIN|MAX|COUNT|COUNTA)\s*\(", re.I)


def split(cell: str) -> tuple[int, int]:
    """"C5" -> (column 3, row 5)."""
    m = _ADDRESS.fullmatch(cell)
    if not m:
        raise ValueError(cell)
    return column_number(m.group(1)), int(m.group(2))


def relative(formula: str, col: int, row: int) -> str:
    """The formula as Excel's R1C1 notation writes it: every reference relative to the cell (``R[-1]C[2]``), or
    absolute where it has a $ (``R5C3``). Two cells hold the same copied formula exactly when this text is equal."""
    strings: list[str] = []

    def keep(m: re.Match[str]) -> str:
        strings.append(m.group(0))
        return f'"{len(strings) - 1}"'

    text = _STRING.sub(keep, formula)

    def part(m: re.Match[str]) -> str:
        if m.group(2):                                     # a cell
            c = "C" + (str(column_number(m.group(2))) if m.group(1) else f"[{column_number(m.group(2)) - col}]")
            r = "R" + (m.group(4) if m.group(3) else f"[{int(m.group(4)) - row}]")
            return r + c
        if m.group(6):                                     # a whole column
            return "C" + (str(column_number(m.group(6))) if m.group(5) else f"[{column_number(m.group(6)) - col}]")
        return "R" + (m.group(8) if m.group(7) else f"[{int(m.group(8)) - row}]")   # a whole row

    def ref(m: re.Match[str]) -> str:
        whole = m.group(0)
        if ":" not in whole and not any(ch.isdigit() for ch in m.group("a")):
            return whole                                   # a bare column letter is a name, not a reference
        start = m.start("a") - m.start(0)
        head, body = whole[:start], whole[start:]
        return head.upper() + _PART.sub(part, body)

    out = REFERENCE.sub(ref, text)
    return re.sub(r'"(\d+)"', lambda m: strings[int(m.group(1))], out)


_MOVE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d*)")
_LAST_ROW, _LAST_COL = 1_048_576, 16_384


def shift(formula: str, rows: int, cols: int) -> str | None:
    """The formula copied ``rows`` down and ``cols`` right, the way Excel fills it: every reference without a $ moves,
    sheet names and text stay. None when a reference would leave the sheet."""
    pieces = _STRING.split(formula)
    texts = _STRING.findall(formula)
    out: list[str] = []

    def move(ref: str) -> str:
        if ref.lstrip("$").isdigit():                      # a whole row
            if ref.startswith("$"):
                return ref
            n = int(ref) + rows
            if not 1 <= n <= _LAST_ROW:
                raise ValueError(ref)
            return str(n)
        m = _MOVE.fullmatch(ref)
        if not m:
            return ref
        dc, letters, dr, row = m.groups()
        c = column_number(letters) + (0 if dc else cols)
        r = int(row) + (0 if dr else rows) if row else None
        if not 1 <= c <= _LAST_COL or (r is not None and not 1 <= r <= _LAST_ROW):
            raise ValueError(ref)
        return f"{dc}{column_letters(c)}{dr}{'' if r is None else r}"

    def ref(m: re.Match[str]) -> str:
        head = f"{m.group('sheet')}!" if m.group("sheet") else ""
        b = m.group("b")
        return head + move(m.group("a")) + (f":{move(b)}" if b else "")

    try:
        for i, piece in enumerate(pieces):
            out.append(REFERENCE.sub(ref, piece))
            if i < len(texts):
                out.append(texts[i])
    except ValueError:
        return None
    return "".join(out)


def family(formula: str) -> str:
    """The formula with every number taken out of its references, so =A5*$B$5 and =A6*$B$6 read the same."""
    text = _STRING.sub('""', formula)
    return REFERENCE.sub(lambda m: re.sub(r"\d+", "#", m.group(0)), text)


def numbers(formula: str) -> list[str]:
    """The numbers typed in a formula that look like assumptions (a rate, a price, a threshold), as written."""
    text = _CALENDAR.sub("D()", _SHEET_QUOTED.sub("S!", _STRING.sub('""', formula)))
    out = []
    for m in _NUMBER.finditer(text):
        v = float(m.group(1)) / (100 if m.group(2) else 1)
        if (v.is_integer() and 0 <= v <= 12) or v in _PLAIN or v < 1e-6:      # tolerances (1E-9) included
            continue
        out.append(m.group(0))
    return out


@dataclass(frozen=True)
class Finding:
    sheet: str      # in upper case, like every key in the package
    cell: str
    kind: str       # one of KINDS
    detail: str     # what the cell holds, or the rows left out
    fix: str = ""   # what the cell should probably hold, when the pattern around it says so
    other: str = ""  # the formula of the cell next to it, for a cell that breaks its block
    axis: int = 0    # that cell is above (0) or to the left (1)
    copies: tuple[str, ...] = ()    # the other cells where the same copied formula gives the same error


@dataclass
class Lint:
    findings: list[Finding] = field(default_factory=list)
    formulas: int = 0
    sheet_names: dict[str, str] = field(default_factory=dict)     # upper case -> as written
    inherited: int = 0      # cells in error only because a cell they read is: not findings of their own

    @property
    def mistakes(self) -> list[Finding]:
        return [f for f in self.findings if f.kind in MISTAKES]

    @property
    def notes(self) -> list[Finding]:
        return [f for f in self.findings if f.kind not in MISTAKES]

    @property
    def ok(self) -> bool:
        return not self.mistakes

    def counts(self) -> dict[str, int]:
        c = Counter(f.kind for f in self.findings)
        return {k: c[k] for k in KINDS}

    def of(self, kind: str) -> list[Finding]:
        return [f for f in self.findings if f.kind == kind]

    def _name(self, sheet: str) -> str:
        return self.sheet_names.get(sheet, sheet)

    def note_groups(self) -> list[tuple[str, str, int, str, str]]:
        """The numbers typed in formulas, one entry per run of copies (a formula copied down forty rows, or across
        twelve months, is one entry): (sheet, first:last cell, cells, numbers, formula of the first cell). Runs down
        a column are taken first; the cells left alone are then joined along their row."""
        down: list[_Run] = []
        open_: dict[tuple[str, int, str], _Run] = {}
        for f in self.notes:
            col, row = split(f.cell)
            typed, _, formula = f.detail.partition(" in ")
            run = open_.get((f.sheet, col, typed))
            if run and run.row2 == row - 1:
                run.row2 = row
            else:
                run = open_[(f.sheet, col, typed)] = _Run(f.sheet, typed, col, row, col, row, formula)
                down.append(run)
        across: list[_Run] = []
        for x in sorted((r for r in down if r.row1 == r.row2), key=lambda r: (r.sheet, r.typed, r.row1, r.col1)):
            last = across[-1] if across else None
            if last and (last.sheet, last.typed, last.row1) == (x.sheet, x.typed, x.row1) and last.col2 == x.col1 - 1:
                last.col2 = x.col1
            else:
                across.append(x)
        runs = [r for r in down if r.row1 != r.row2] + across
        return sorted((r.entry() for r in runs), key=lambda e: (e[0], split(e[1].split(":")[0])[::-1]))

    def grouped_notes(self) -> list[tuple[str, str, int, str]]:
        """``note_groups`` as text: (sheet, first:last cell, cells, "numbers in formula")."""
        def more(cells: str) -> str:
            a, _, b = cells.partition(":")
            if not b:
                return ""
            return " (and the cells below)" if split(a)[0] == split(b)[0] else " (and the cells to the right)"
        return [(s, cells, n, f"{typed} in {formula}{more(cells)}")
                for s, cells, n, typed, formula in self.note_groups()]

    def lines(self, notes: bool = True) -> list[str]:
        out = [f"{self._name(f.sheet)}!{f.cell}  {LABELS[f.kind]}: {f.detail}"
               + (f"; probably {f.fix}" if f.fix else "") for f in self.mistakes]
        if notes:
            out += [f"{self._name(s)}!{cells}  {LABELS['hardcoded']}: {d}" for s, cells, _, d in self.grouped_notes()]
        return out

    def print(self, notes: bool = False) -> None:
        groups, m = len(self.grouped_notes()), len(self.mistakes)
        print(f"{self.formulas} formulas read: {m} likely {'mistake' if m == 1 else 'mistakes'}; "
              + (f"numbers typed in {len(self.notes)} formulas, in {groups} {'place' if groups == 1 else 'places'}"
                 if self.notes else "no number typed in a formula"))
        for line in self.lines(notes):
            print(f"  {line}")
        if self.inherited:
            print(f"  ({self.inherited} more in error only because a cell they read is)")
        if self.notes and not notes:
            print("  (--notes lists the numbers typed in formulas)")
        print("No likely mistake found." if self.ok else "Likely mistakes found: look at the cells above.")

    def annotations(self, path: str, limit: int = 10) -> list[str]:
        """GitHub workflow commands, one per likely mistake, which show on the pull request's page. GitHub keeps ten
        per step; the job summary has the rest."""
        def esc(s: str, prop: bool = False) -> str:
            s = s.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
            return s.replace(":", "%3A").replace(",", "%2C") if prop else s
        return [f"::error file={esc(path, True)},title={esc(f'{self._name(f.sheet)}!{f.cell}', True)}::"
                + esc(f"{LABELS[f.kind]}: {f.detail}" + (f"; probably {f.fix}" if f.fix else ""))
                for f in self.mistakes[:limit]]

    def markdown(self, title: str = "excel-twin lint", limit: int = 50) -> str:
        m = len(self.mistakes)
        verdict = "no likely mistake" if self.ok else f"{m} likely {'mistake' if m == 1 else 'mistakes'}"
        head = f"### {title}: {verdict}\n\n{self.formulas} formulas read; numbers typed in {len(self.notes)}.\n"
        rows = self.mistakes[:limit]
        if not rows:
            return head
        table = "\n| Cell | Problem | Detail | Probably |\n|---|---|---|---|\n" + "".join(
            f"| `{self._name(f.sheet)}!{f.cell}` | {LABELS[f.kind]} | {_cell(f.detail)} | "
            f"{f'`{_cell(f.fix)}`' if f.fix else ''} |\n" for f in rows)
        more = f"\n…and {len(self.mistakes) - limit} more.\n" if len(self.mistakes) > limit else ""
        return head + table + more


@dataclass
class _Run:
    """Cells with the same numbers typed in them, next to each other: a column (row1..row2) or a row (col1..col2)."""
    sheet: str
    typed: str
    col1: int
    row1: int
    col2: int
    row2: int
    formula: str

    def entry(self) -> tuple[str, str, int, str, str]:
        a, b = f"{column_letters(self.col1)}{self.row1}", f"{column_letters(self.col2)}{self.row2}"
        n = (self.row2 - self.row1 + 1) * (self.col2 - self.col1 + 1)
        return (self.sheet, a if a == b else f"{a}:{b}", n, self.typed, self.formula)


LABELS = {
    "inconsistent": "differs from the formulas around it",
    "pasted": "a number where the column has formulas",
    "short_total": "total leaves out cells",
    "error": "formula error",
    "hardcoded": "number typed in a formula",
}


#: a form that comes back this many times in one line is a pattern, not a slip
REPEATED = 4
_SERIES = (re.compile(r"=\+?R\[-1\]C\[0\](\s*[+-]\s*\d+(\.\d+)?)?\s*$"),
           re.compile(r"=\+?R\[0\]C\[-1\](\s*[+-]\s*\d+(\.\d+)?)?\s*$"))
_ARITHMETIC = re.compile(r"=[\d\s.,+\-*/%()^]*$")
NEXT = ("above", "to the left")


def _cell(text: str) -> str:
    """Text for a Markdown table cell."""
    return text.replace("|", "\\|").replace("`", "'")


def _shown(v: object) -> str:
    """A number as the page shows it: 20 rather than 20.0."""
    return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)


def _is_number(v: object) -> bool:
    """A number as the cell stores it; a date is one (openpyxl gives it as a date, the page as its serial number)."""
    return isinstance(v, (int, float, datetime.date, datetime.time)) and not isinstance(v, bool)


def _lines(keys: Iterable[tuple[str, str]]) -> dict[tuple[str, int, int], dict[int, tuple[str, str]]]:
    """Cells grouped by sheet and line, both ways: (sheet, 0, column) -> {row: key} and
    (sheet, 1, row) -> {column: key}."""
    out: dict[tuple[str, int, int], dict[int, tuple[str, str]]] = {}
    for key in keys:
        col, row = split(key[1])
        out.setdefault((key[0], 0, col), {})[row] = key
        out.setdefault((key[0], 1, row), {})[col] = key
    return out


def _errors(formulas: Formulas, values: Values, rel: Mapping[tuple[str, str], str]
            ) -> tuple[list[list[tuple[str, str]]], int]:
    """The formulas in error, one list per copied formula and error value (first cell first), and how many more cells
    are in error only because a cell they read is. When every error reads another one (a circle), all are kept."""
    bad = [k for k in formulas if isinstance(v := values.get(k), str) and v.startswith(ERRORS)]
    rows: dict[str, dict[int, list[int]]] = {}
    for k, v in values.items():
        if isinstance(v, str) and v.startswith(ERRORS):
            col, row = split(k[1])
            rows.setdefault(k[0], {}).setdefault(col, []).append(row)
    for cols in rows.values():
        for r in cols.values():
            r.sort()

    def reads_error(key: tuple[str, str]) -> bool:
        me = split(key[1])
        for a in references(formulas[key], key[0]):
            for col, r in rows.get(a.sheet, {}).items():
                if a.col1 <= col <= a.col2:
                    i = bisect_left(r, a.row1)
                    if i < len(r) and r[i] <= a.row2 and not (a.sheet == key[0] and (col, r[i]) == me
                                                              and (i + 1 == len(r) or r[i + 1] > a.row2)):
                        return True
        return False

    roots = [k for k in bad if not reads_error(k)] or bad
    groups: dict[tuple[str, str, str], list[tuple[str, str]]] = {}
    for k in sorted(roots, key=lambda k: (k[0], *split(k[1])[::-1])):
        groups.setdefault((k[0], rel[k], str(values[k])), []).append(k)
    return list(groups.values()), len(bad) - len(roots)


def lint(formulas: Formulas, values: Values, sheet_names: Mapping[str, str] | None = None) -> Lint:
    """Look for cells that break the pattern of their block. ``formulas`` and ``values`` are keyed like the rest of the
    package; ``values`` are the saved values (``values_from_saved``), needed for pasted numbers, totals and errors."""
    rel: dict[tuple[str, str], str] = {}
    for key, f in formulas.items():
        col, row = split(key[1])
        rel[key] = relative(f, col, row)
    found: dict[tuple[str, str, str], Finding] = {}

    def add(key: tuple[str, str], kind: str, detail: str, fix: str = "", other: str = "", axis: int = 0) -> None:
        found.setdefault((key[0], key[1], kind), Finding(key[0], key[1], kind, detail, fix, other, axis))

    def copy_of(other: tuple[str, str], key: tuple[str, str]) -> str:
        """The neighbour's formula filled into this cell, if it lands on the neighbour's pattern."""
        (c0, r0), (c1, r1) = split(other[1]), split(key[1])
        f = shift(formulas[other], r1 - r0, c1 - c0)
        return f if f is not None and relative(f, c1, r1) == rel[other] else ""

    filled = set(formulas) | {k for k, v in values.items() if v is not None and v != ""}
    lines = _lines(filled)

    def form(line: Mapping[int, tuple[str, str]], i: int) -> str | None:
        k = line.get(i)
        return rel.get(k) if k else None

    def copied_across(key: tuple[str, str], axis: int) -> bool:
        """Whether the cell holds the same formula as a neighbour on the other axis, copied (same relative form) or
        written row by row with absolute references (the same text but for its numbers)."""
        col, row = split(key[1])
        line, i = (lines[(key[0], 1, row)], col) if axis == 0 else (lines[(key[0], 0, col)], row)
        others = [line.get(i - 1), line.get(i + 1)]
        return any(o in rel and (rel[o] == rel[key] or family(formulas[o]) == family(formulas[key])) for o in others)

    def reads_line(key: tuple[str, str], axis: int) -> bool:
        """Whether the formula reads its own column (axis 0) or row (axis 1), as a ratio or a growth rate under the
        figures it compares does."""
        col, row = split(key[1])
        return any(a.sheet == key[0] and ((a.col1 <= col <= a.col2) if axis == 0 else (a.row1 <= row <= a.row2))
                   for a in references(formulas[key], key[0]))

    def cut_off(key: tuple[str, str], other: tuple[str, str], axis: int) -> bool:
        """Whether the neighbour's formula says nothing about this cell: a running series (the cell before, or the
        cell before plus a step), which a typed number or another step restarts; plain arithmetic on typed numbers;
        a formula that has lost its own references."""
        return bool(_SERIES[axis].match(rel[other]) and (key not in rel or _SERIES[axis].match(rel[key]))
                    or _ARITHMETIC.match(formulas[other]) or "#REF!" in formulas[other])

    # columns before rows, so that a cell out of pattern both ways is always reported against the cell above it (a set
    # has no fixed order: without this the choice would change from one run to the next)
    for (_, axis, _), line in sorted(lines.items(), key=lambda item: item[0][1]):
        forms = Counter(rel[k] for k in line.values() if k in rel)
        for i, k in line.items():
            d = form(line, i - 1)
            if d is None or form(line, i + 1) != d:
                continue                       # the same copied formula must touch the cell on both sides ...
            if form(line, i - 2) != d and form(line, i + 2) != d:
                continue                       # ... and run on for two cells on at least one side
            if cut_off(k, line[i - 1], axis):
                continue
            if k in rel:
                # a form that comes back REPEATED times in the line (a quarter's cell, a block's last row) is a
                # pattern of its own
                if (rel[k] != d and forms[rel[k]] < REPEATED and not _SUBTOTAL.match(formulas[k])
                        and not copied_across(k, axis)
                        and not (reads_line(k, axis) and not reads_line(line[i - 1], axis))):
                    add(k, "inconsistent", f"{formulas[k]}, where the cell {NEXT[axis]} holds {formulas[line[i - 1]]}",
                        copy_of(line[i - 1], k), formulas[line[i - 1]], axis)
            elif _is_number(values.get(k)):
                add(k, "pasted", f"{_shown(values[k])}, where the cell {NEXT[axis]} holds {formulas[line[i - 1]]}",
                    copy_of(line[i - 1], k), formulas[line[i - 1]], axis)
    for key, f in formulas.items():
        m = _SUMS.match(f)
        if not m:
            continue
        col, row = split(key[1])
        (c1, r1), (c2, r2) = split(m.group("a").replace("$", "")), split(m.group("b").replace("$", ""))
        # a column (or row) total that stops one or two cells before itself: the cells it leaves out must look like
        # the last one it counts, a number like a number or the same copied formula
        if c1 == c2 == col and r1 < r2 and row - 3 <= r2 < row - 1:
            last = (key[0], f"{column_letters(col)}{r2}")
            gap = [(key[0], f"{column_letters(col)}{r}") for r in range(r2 + 1, row)]
        elif r1 == r2 == row and c1 < c2 and col - 3 <= c2 < col - 1:
            last = (key[0], f"{column_letters(c2)}{row}")
            gap = [(key[0], f"{column_letters(c)}{row}") for c in range(c2 + 1, col)]
        else:
            continue
        if all((g in rel and rel[g] == rel.get(last)) or (last not in rel and g not in rel and _is_number(values.get(g))
               and _is_number(values.get(last))) for g in gap):
            left = gap[0][1] if len(gap) == 1 else f"{gap[0][1]}:{gap[-1][1]}"
            end = _MOVE.fullmatch(m.group("b"))
            assert end is not None
            dc, letters, dr, _ = end.groups()
            last_col, last_row = split(gap[-1][1])
            new_end = f"{dc}{column_letters(last_col)}{dr}{last_row}"
            add(key, "short_total", f"{f} leaves out {left}", f[:m.start("b")] + new_end + f[m.end("b"):])
    errors, inherited = _errors(formulas, values, rel)
    for same in errors:
        v = values[same[0]]
        more = f" (and {len(same) - 1} {'copy' if len(same) == 2 else 'copies'})" if len(same) > 1 else ""
        found[(*same[0], "error")] = Finding(*same[0], "error", f"{formulas[same[0]]} gives {v}{more}",
                                             copies=tuple(k[1] for k in same[1:]))
    for key, f in formulas.items():
        typed = numbers(f)
        if typed:
            add(key, "hardcoded", f"{', '.join(typed)} in {f}")
    order = {k: i for i, k in enumerate(KINDS)}

    def place(f: Finding) -> tuple[str, int, int, int]:
        col, row = split(f.cell)
        return (f.sheet, order[f.kind], row, col)

    names = dict(sheet_names or {})
    return Lint(sorted(found.values(), key=place), len(formulas), names, inherited)


def read(path: Path) -> tuple[Formulas, dict[tuple[str, str], object], dict[str, str]]:
    """A saved workbook as ``lint`` reads it: formulas, the values it last calculated, and the sheet names as written,
    in workbook order."""
    from ._cells import load
    wb = load(path, read_only=True)
    try:
        names = {ws.title.upper(): ws.title for ws in wb.worksheets}
    finally:
        wb.close()
    return formulas_from_file(path), values_from_saved(path), names


def lint_file(path: Path) -> Lint:
    """``lint`` on a saved workbook: its formulas and the values it last calculated."""
    formulas, values, names = read(path)
    return lint(formulas, values, names)
