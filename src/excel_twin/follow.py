"""
What a formula reads, when the answer is not in its text alone.

``refs`` finds the references written in a formula. Here the rest of the workbook answers for what stands for one: a
defined name, also one built on other names or on OFFSET; a table's column (``Sales[Amount]``, ``[@Price]``); a run of
sheets (``Jan:Mar!B3``); and OFFSET and INDIRECT, whose target depends on values. For those two the arguments are worked
out from the values last saved, as far as a small calculator goes: numbers, texts, cells, + - * / &, ROW, COLUMN, ROWS,
COLUMNS, COUNT, COUNTA and an exact MATCH. When it does not go far enough the formula is reported as not followed to
the end, never skipped in silence. web/follow.js does the same in the page.
"""
from __future__ import annotations

import datetime
import math
import re
from collections.abc import Callable
from dataclasses import dataclass, field

from .refs import MAX_COL, MAX_ROW, Area, area, column_letters, found, mask, split
from .workbook import Key, Table, Workbook

_IDENT = r"[^\W\d]\w*(?:\.\w+)*|\\[\w.]*"
# A defined name, or a table named whole: an identifier that is not a function call, a sheet or part of a reference.
NAME = re.compile(rf"(?<![\w.$'!\\\]])(?:(?P<sheet>'[^']*'|[^\W\d][\w.]*)!)?(?P<name>{_IDENT})(?![\w.(!\[])")
_POINTER = re.compile(r"(?<![\w.])(?:OFFSET|INDIRECT)\s*\(", re.I)
# On masked text: a table's brackets, with the table's name when it is written, not another workbook's
# ([1]Data!B3, [1]!Sales[Amount]).
_TABLE = re.compile(r"(?P<outside>!)?(?P<name>[^\W\d][\w.]*)?(?P<bracket>\[ *\])(?![\w.]*!)")
_ITEM = re.compile(r"\[((?:[^\[\]']|'.)*)\]|([^\[\],:]+)|([,:])")
_NUMBER = re.compile(r"\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?", re.I)
_TEXT = re.compile(r'"((?:[^"]|"")*)"')
_CALL = re.compile(r"([A-Z][A-Z0-9.]*)\s*\(", re.I)
# What makes a name mean something else from one cell to the next: its own row or column.
_HERE = re.compile(r"\b(?:ROW|COLUMN)\s*\(\s*\)|@|#This Row", re.I)
_DEPTH = 12                                      # names built on names; a circle stops here


class _Unknown(Exception):
    """The calculator does not know: only a spreadsheet can say where this points."""


@dataclass
class Reads:
    """What a formula reads: rectangles of cells, and whether that is all (False: OFFSET or INDIRECT also reads cells
    that only a calculation can name)."""
    areas: list[Area] = field(default_factory=list)
    complete: bool = True


class Follower:
    """Follows the references of one workbook's formulas; what it learns about names and columns is kept."""

    def __init__(self, book: Workbook) -> None:
        self.book = book
        self.order = [s.upper() for s in book.sheets]
        self._named: dict[tuple[str, str], Reads] = {}
        self._columns: dict[tuple[str, int], list[tuple[int, object]]] | None = None
        self._matches: dict[tuple[Area, object], int | None] = {}
        self._counts: dict[tuple[Area, bool], int] = {}

    def reads(self, formula: str, cell: Key) -> Reads:
        """Everything ``formula``, written in ``cell``, reads."""
        return self._reads(formula, cell, 0)

    def _reads(self, formula: str, cell: Key, depth: int) -> Reads:
        out = Reads()
        for m in found(formula):
            a = area(m, cell[0])
            if a is not None and (m["sheet"] or not depth):      # a name's reference with no sheet has no fixed place
                out.areas.extend(self._sheets(a))
        blank = mask(formula)
        if "[" in blank:
            for m in _TABLE.finditer(blank):
                if not m["outside"]:
                    out.areas.extend(self._table(m["name"], formula[m.start("bracket") + 1:m.end("bracket") - 1], cell))
        if self.book.names or self.book.tables:
            for m in NAME.finditer(blank):
                self._name(formula[m.start("sheet"):m.end("sheet")] if m["sheet"] else "", m["name"], cell, depth, out)
        for m in _POINTER.finditer(blank):
            try:
                target, _ = _Calculator(self, formula, cell, depth).atom(m.start())
            except (_Unknown, ValueError, ZeroDivisionError, OverflowError, RecursionError):
                out.complete = False
                continue
            if isinstance(target, Area):
                out.areas.extend(self._sheets(target))
        return out

    def _sheets(self, a: Area) -> list[Area]:
        first, colon, last = a.sheet.partition(":")
        if not colon:
            return [a]
        if first not in self.order or last not in self.order:
            return []
        i, j = sorted((self.order.index(first), self.order.index(last)))
        return [Area(s, a.col1, a.row1, a.col2, a.row2) for s in self.order[i:j + 1]]

    def lookup(self, sheet: str, name: str, cell: Key) -> str | None:
        """The key in ``names`` of a name used in ``cell``: the sheet's own first, then the workbook's."""
        own = sheet.strip("'").replace("''", "'").upper() if sheet else cell[0]
        for key in (f"{own}!{name.upper()}", name.upper()):
            if key in self.book.names:
                return key
        return None

    def _name(self, sheet: str, name: str, cell: Key, depth: int, out: Reads) -> None:
        key = self.lookup(sheet, name, cell)
        if key is None:
            table = self.book.tables.get(name.upper())
            if table is not None and not sheet:
                out.areas.append(_body(table))
            return
        if depth >= _DEPTH:
            return
        known = self._named.get((key, cell[0]))
        if known is None:
            text = self.book.names[key]
            known = self._reads(f"={text}", cell, depth + 1)
            if not _HERE.search(text):
                self._named[(key, cell[0])] = known
        out.areas.extend(known.areas)
        out.complete &= known.complete

    def _table(self, name: str | None, inside: str, cell: Key) -> list[Area]:
        if name:
            table = self.book.tables.get(name.upper())
        else:                                    # [@Price] with no name: the table the cell is in
            col, row = split(cell[1])
            table = next((t for t in self.book.tables.values() if t.sheet == cell[0] and t.col1 <= col <= t.col2
                          and t.row1 <= row <= t.row2), None)
        return [] if table is None else structured(table, inside, cell)

    # --- what the calculator asks about values ----------------------------------------------------------------------

    def column(self, sheet: str, col: int) -> list[tuple[int, object]]:
        """The (row, value) of a column's cells, by row."""
        if self._columns is None:
            self._columns = {}
            for (s, ref), v in self.book.values.items():
                c, r = split(ref)
                self._columns.setdefault((s, c), []).append((r, v))
            for cells in self._columns.values():
                cells.sort(key=lambda x: x[0])
        return self._columns.get((sheet, col), [])

    def count(self, a: Area, numbers: bool) -> int:
        n = self._counts.get((a, numbers))
        if n is None:
            n = sum(1 for c in range(a.col1, min(a.col2, a.col1 + 200) + 1) for r, v in self.column(a.sheet, c)
                    if a.row1 <= r <= a.row2 and (not numbers or not isinstance(v, (str, bool))))
            self._counts[(a, numbers)] = n
        return n

    def match(self, value: object, a: Area) -> int:
        wanted = value.upper() if isinstance(value, str) else value
        key = (a, wanted)
        if key not in self._matches:
            def same(v: object) -> bool:
                return ((v.upper() if isinstance(v, str) else v) == wanted
                        and isinstance(v, bool) is isinstance(value, bool))
            at: int | None = None
            if a.col1 == a.col2:
                at = next((r - a.row1 + 1 for r, v in self.column(a.sheet, a.col1)
                           if a.row1 <= r <= a.row2 and same(v)), None)
            elif a.row1 == a.row2:
                get = self.book.values.get
                at = next((c - a.col1 + 1 for c in range(a.col1, a.col2 + 1)
                           if same(get((a.sheet, f"{column_letters(c)}{a.row1}")))), None)
            self._matches[key] = at
        found_at = self._matches[key]
        if found_at is None:
            raise _Unknown
        return found_at


def _body(t: Table) -> Area:
    return Area(t.sheet, t.col1, min(t.row1 + t.headers, t.row2), t.col2, max(t.row2 - t.totals, t.row1))


def structured(t: Table, inside: str, cell: Key) -> list[Area]:
    """The cells of ``Table[inside]``: columns, one or a run of them, in the rows the # items name (the data rows when
    there is none; the cell's own row for @ and #This Row)."""
    rows: list[tuple[int, int]] = []
    names: list[str] = []
    run = False
    body = _body(t)

    def item(text: str) -> None:
        text = re.sub(r"'(.)", r"\1", text).strip().upper()
        if text == "#ALL":
            rows.append((t.row1, t.row2))
        elif text == "#HEADERS":
            rows.append((t.row1, t.row1 + t.headers - 1))
        elif text == "#TOTALS":
            rows.append((t.row2 - t.totals + 1, t.row2))
        elif text == "#DATA":
            rows.append((body.row1, body.row2))
        elif text == "#THIS ROW":
            rows.append((split(cell[1])[1],) * 2)
        elif text:
            names.append(text)

    if inside.startswith("@"):
        item("#This Row")
        inside = inside[1:]
    if "[" in inside:
        for m in _ITEM.finditer(inside):
            if m[1] is not None:
                item(m[1])
            elif m[3] == ":":
                run = True
            elif m[2] and m[2].strip():
                item(m[2])
    else:
        item(inside)
    spans = [(t.columns.index(n),) * 2 for n in names if n in t.columns] if names else [(0, t.col2 - t.col1)]
    if run and len(spans) == 2:
        spans = [(min(spans[0][0], spans[1][0]), max(spans[0][0], spans[1][0]))]
    return [Area(t.sheet, t.col1 + c1, r1, t.col1 + c2, r2)
            for r1, r2 in rows or [(body.row1, body.row2)] if r1 <= r2 for c1, c2 in spans]


Value = float | str | bool | Area | None


def _serial(x: object) -> object:
    """A date as the number the cell stores."""
    if isinstance(x, (datetime.date, datetime.time, datetime.timedelta)):
        from openpyxl.utils.datetime import to_excel
        serial: object = to_excel(x)  # type: ignore[no-untyped-call]
        return serial
    return x


class _Calculator:
    """Just enough arithmetic to work out the arguments of OFFSET and INDIRECT from saved values. Every method takes a
    position in the text and gives back a value and the position after it."""

    def __init__(self, follower: Follower, text: str, cell: Key, depth: int) -> None:
        self.f, self.text, self.cell, self.depth = follower, text, cell, depth
        self.refs = {m.start(): m for m in found(text)}

    def _skip(self, i: int) -> int:
        while i < len(self.text) and self.text[i] in " \n\r\t":
            i += 1
        return i

    def _peek(self, i: int) -> str:
        return self.text[i] if i < len(self.text) else ""

    def expression(self, i: int) -> tuple[Value, int]:
        value, i = self._sum(i)
        while self._peek(i) == "&":
            other, i = self._sum(i + 1)
            value = self._string(value) + self._string(other)
        return value, i

    def _binary(self, i: int, below: Callable[[int], tuple[Value, int]], signs: str) -> tuple[Value, int]:
        value, i = below(i)
        while (sign := self._peek(i)) and sign in signs:
            other, i = below(i + 1)
            a, b = self._float(value), self._float(other)
            value = a + b if sign == "+" else a - b if sign == "-" else a * b if sign == "*" else a / b
        return value, i

    def _sum(self, i: int) -> tuple[Value, int]:
        return self._binary(i, self._product, "+-")

    def _product(self, i: int) -> tuple[Value, int]:
        return self._binary(i, self._signed, "*/")

    def _signed(self, i: int) -> tuple[Value, int]:
        i = self._skip(i)
        if self._peek(i) in ("-", "+"):
            value, j = self._signed(i + 1)
            return (-self._float(value) if self.text[i] == "-" else value), j
        return self.atom(i)

    def atom(self, i: int) -> tuple[Value, int]:
        i = self._skip(i)
        value: Value
        if self._peek(i) == "(":
            value, i = self.expression(i + 1)
            if self._peek(i) != ")":
                raise _Unknown
            return value, self._skip(i + 1)
        if (m := self.refs.get(i)) is not None:
            a = area(m, self.cell[0])
            if a is None or ":" in a.sheet or (self.depth and not m["sheet"]):
                raise _Unknown
            return a, self._skip(m.end())
        if (m := _TEXT.match(self.text, i)) is not None:
            return m[1].replace('""', '"'), self._skip(m.end())
        if (m := _NUMBER.match(self.text, i)) is not None:
            return float(m[0]), self._skip(m.end())
        if (m := _CALL.match(self.text, i)) is not None:
            args, i = self._arguments(m.end())
            return self._call(m[1].upper(), args), self._skip(i)
        if (m := NAME.match(self.text, i)) is not None:
            return self._named(m["sheet"] or "", m["name"]), self._skip(m.end())
        raise _Unknown

    def _arguments(self, i: int) -> tuple[list[Value], int]:
        """The arguments of a call, from after its "(" to after its ")"; one left empty is None."""
        args: list[Value] = []
        while True:
            i = self._skip(i)
            if self._peek(i) in (",", ")"):
                value: Value = None
            else:
                value, i = self.expression(i)
            args.append(value)
            if self._peek(i) == ")":
                return args, i + 1
            if self._peek(i) != ",":
                raise _Unknown
            i += 1

    def _named(self, sheet: str, name: str) -> Value:
        if not sheet and name.upper() in ("TRUE", "FALSE"):
            return name.upper() == "TRUE"
        key = self.f.lookup(sheet, name, self.cell)
        if key is None or self.depth >= _DEPTH:
            raise _Unknown
        inner = _Calculator(self.f, self.f.book.names[key], self.cell, self.depth + 1)
        value, end = inner.expression(0)
        if end != len(inner.text):
            raise _Unknown
        return value

    def _call(self, name: str, args: list[Value]) -> Value:
        first = args[0]
        if name == "INDIRECT":
            if len(args) > 1 and (args[1] is None or not self._float(args[1])):
                raise _Unknown                   # R1C1 notation
            return self._address(self._string(first))
        if name in ("ROW", "COLUMN") and first is None:
            return float(split(self.cell[1])[name == "ROW"])
        if name == "MATCH":
            if len(args) != 3 or not isinstance(args[1], Area) or (args[2] is not None and self._float(args[2]) != 0):
                raise _Unknown
            return float(self.f.match(self._scalar(first), args[1]))
        if name in ("COUNT", "COUNTA"):
            if not all(isinstance(a, Area) for a in args):
                raise _Unknown
            return float(sum(self.f.count(a, name == "COUNT") for a in args if isinstance(a, Area)))
        if not isinstance(first, Area):
            raise _Unknown
        if name in ("ROW", "COLUMN"):
            return float(first.row1 if name == "ROW" else first.col1)
        if name == "ROWS":
            return float(first.row2 - first.row1 + 1)
        if name == "COLUMNS":
            return float(first.col2 - first.col1 + 1)
        if name == "OFFSET" and 3 <= len(args) <= 5:
            return self._offset(first, [*args[1:], None, None][:4])
        raise _Unknown

    def _offset(self, base: Area, args: list[Value]) -> Area:
        rows, cols = (int(math.floor(self._float(a))) for a in args[:2])
        height = base.row2 - base.row1 + 1 if args[2] is None else int(self._float(args[2]))
        width = base.col2 - base.col1 + 1 if args[3] is None else int(self._float(args[3]))
        if not height or not width:
            raise _Unknown
        r1, c1 = base.row1 + rows, base.col1 + cols
        r2, c2 = r1 + height - (1 if height > 0 else -1), c1 + width - (1 if width > 0 else -1)
        r1, r2, c1, c2 = min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)
        if r1 < 1 or c1 < 1 or r2 > MAX_ROW or c2 > MAX_COL:
            raise _Unknown
        return Area(base.sheet, c1, r1, c2, r2)

    def _address(self, text: str) -> Area:
        text = text.strip()
        m = next(found(text), None)
        if m is not None and m.span() == (0, len(text)):
            a = area(m, self.cell[0])
            if a is not None:
                return a
        value = self._named("", text) if NAME.fullmatch(text) else None
        if not isinstance(value, Area):
            raise _Unknown
        return value

    def _scalar(self, v: Value) -> object:
        if not isinstance(v, Area):
            return v
        if (v.col1, v.row1) != (v.col2, v.row2):
            raise _Unknown
        return self.f.book.values.get((v.sheet, f"{column_letters(v.col1)}{v.row1}"))

    def _float(self, v: Value) -> float:
        x = _serial(self._scalar(v))
        if x is None:
            return 0.0
        if isinstance(x, (bool, int, float)):
            return float(x)
        if isinstance(x, str) and _NUMBER.fullmatch(x.strip()):
            return float(x)
        raise _Unknown

    def _string(self, v: Value) -> str:
        x = _serial(self._scalar(v))
        if x is None:
            return ""
        if isinstance(x, bool):
            return "TRUE" if x else "FALSE"
        if isinstance(x, (int, float)):
            return f"{x:.15g}"
        if isinstance(x, str) and not x.startswith("#"):
            return x
        raise _Unknown
