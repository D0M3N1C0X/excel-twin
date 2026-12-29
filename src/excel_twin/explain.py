"""
A guide to a workbook somebody else made, in plain words: which sheets hold data and which calculate, the numbers
typed in and how many formulas use them, each calculation once with what it does, and the results nothing else reads.

    excel-twin explain model.xlsx [--lang it] [--html guide.html]

It is written by rule, from the formulas and the labels next to the cells: no AI, nothing sent anywhere, and the same
file always gives the same guide. A block of copied formulas is one calculation, so a workbook of two million formulas
is explained by the few hundred that differ. ``explain`` gives the facts with no language in them, ``document`` words
them, ``markdown`` and ``html`` write them down. web/explain.js does the same in the page; CI checks that both give the
same document.
"""
from __future__ import annotations

import datetime
import math
import re
from bisect import bisect_left, bisect_right
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from html import escape
from pathlib import Path
from typing import Any

from .follow import Follower
from .refs import MAX_ROW, Area, column_letters, relative, split
from .refs import area as area_of
from .words import fill, join, number, say, tree, words
from .workbook import Key, Workbook, read

Cell = str | list[str]                           # text, or ["code", formula]
Block = list[Any]                                # ["h", text] | ["p", text] | ["table", head, rows] | ["map", svg]...

STEPS_PER_SHEET, STEPS, INPUTS, RESULTS = 12, 60, 25, 15
#: longer than this, a formula in words is harder to read than the formula
LONGEST = 240
_CHECKS = re.compile(r"RECONCIL|RICONCIL|CHECK|CONTROLL|VERIFIC|QUADRATUR")
_GAP = 500                                       # empty rows a column of data may have and still be one block
_LIST = 12                                       # a column this short, named cell by cell, is listed that way
_UP, _LEFT, _TOP = 50, 30, 20                    # how far a label is looked for
_NUMERIC = re.compile(r"[0-9 .,%€$£+\-()/:]*")


@dataclass
class Rect:
    """A rectangle of cells, in column and row numbers."""
    col1: int
    row1: int
    col2: int
    row2: int

    @property
    def cells(self) -> int:
        return (self.col2 - self.col1 + 1) * (self.row2 - self.row1 + 1)

    @property
    def ref(self) -> str:
        a, b = f"{column_letters(self.col1)}{self.row1}", f"{column_letters(self.col2)}{self.row2}"
        return a if a == b else f"{a}:{b}"

    @property
    def order(self) -> tuple[int, int]:
        return self.row1, self.col1


@dataclass
class Group:
    """The cells of a sheet that hold the same copied formula."""
    sheet: str
    rects: list[Rect]                            # the largest first
    cells: int
    reads: list[Area] = field(default_factory=list)


def rectangles(cells: Iterable[tuple[int, int]], gap: int = 0) -> list[Rect]:
    """(column, row) cells as rectangles: runs down each column, then columns next to each other with the same rows.
    ``gap`` empty rows do not end a run."""
    runs: dict[tuple[int, int], list[Rect]] = {}
    last: Rect | None = None
    for col, row in sorted(cells):
        if last and last.col1 == col and row - last.row2 <= gap + 1:
            last.row2 = row
        else:
            if last:
                runs.setdefault((last.row1, last.row2), []).append(last)
            last = Rect(col, row, col, row)
    if last:
        runs.setdefault((last.row1, last.row2), []).append(last)
    out: list[Rect] = []
    for same in runs.values():
        for r in same:
            if out and (out[-1].row1, out[-1].row2, out[-1].col2) == (r.row1, r.row2, r.col1 - 1):
                out[-1].col2 = r.col1
            else:
                out.append(r)
    return sorted(out, key=lambda r: (-r.cells, r.order))


def _short(text: str) -> str:
    """A text on one line, cut when it is long."""
    text = " ".join(text.split())
    return text if len(text) <= 48 else text[:47].rstrip() + "…"


class Labels:
    """The texts next to the cells, which is all a workbook says about what its numbers are."""

    def __init__(self, book: Workbook) -> None:
        self.values = book.values

    def text(self, sheet: str, col: int, row: int) -> str:
        v = self.values.get((sheet, f"{column_letters(col)}{row}"))
        if not isinstance(v, str) or v.startswith("#"):
            return ""
        text = _short(v)
        return "" if _NUMERIC.fullmatch(text) else text

    def _year(self, sheet: str, col: int, row: int) -> str:
        v = self.values.get((sheet, f"{column_letters(col)}{row}"))
        ok = isinstance(v, (int, float)) and not isinstance(v, bool) and v == int(v) and 1990 <= v <= 2100
        return str(int(v)) if ok and isinstance(v, (int, float)) else ""

    def head(self, sheet: str, col: int, row: int) -> str:
        """The nearest text above, or a year just above; else the first text at the top of the column."""
        if row > 1 and (year := self._year(sheet, col, row - 1)):
            return year
        for r in range(row - 1, max(0, row - 1 - _UP), -1):
            if text := self.text(sheet, col, r):
                return text
        for r in range(1, min(row, _TOP) + 1):
            if text := self.text(sheet, col, r):
                return text
        return ""

    def side(self, sheet: str, col: int, row: int) -> tuple[str, bool]:
        """The nearest text to the left, and whether nothing stands between it and the cell."""
        near = True
        for c in range(col - 1, max(0, col - 1 - _LEFT), -1):
            if text := self.text(sheet, c, row):
                return text, near
            near = near and self.values.get((sheet, f"{column_letters(c)}{row}")) in (None, "")
        return "", near

    def heads(self, sheet: str, r: Rect) -> str:
        return self._span(self.head(sheet, r.col1, r.row1), self.head(sheet, r.col2, r.row1))

    @staticmethod
    def _span(first: str, last: str) -> str:
        return f"{first} … {last}" if first and last and first != last else first or last

    def of(self, sheet: str, r: Rect, own: tuple[bool, bool] = (False, False)) -> str:
        """What a rectangle is called; "" when no text says. ``own``: it lies in the row, or in the column, of the
        formula that reads it, so that row's (that column's) label would say nothing."""
        if r.col1 == r.col2 and r.row1 == r.row2:
            head = self.head(sheet, r.col1, r.row1)
            side, near = self.side(sheet, r.col1, r.row1)
            if own[0]:
                return head or side
            if head and not near and head == self.text(sheet, r.col1, r.row1 - 1):
                return head                      # an assumption under its own heading, beside a table
            return f"{side}, {head}" if side and head and not near and not own[1] else side or head
        if r.row1 == r.row2 and not own[0]:
            return self.side(sheet, r.col1, r.row1)[0] or self.heads(sheet, r)
        heads = self.heads(sheet, r)
        if heads or own[0]:
            return heads
        return self._span(self.side(sheet, r.col1, r.row1)[0], self.side(sheet, r.col1, min(r.row2, MAX_ROW))[0])

    def one_by_one(self, sheet: str, r: Rect) -> list[Rect]:
        """The cells of a short list of assumptions, each with its own name beside it; else the rectangle as it is."""
        if r.col1 != r.col2 or not 1 < r.cells <= _LIST or self.heads(sheet, r):
            return [r]
        rows = [n for n in range(r.row1, r.row2 + 1) if (sheet, f"{column_letters(r.col1)}{n}") in self.values]
        names = [self.side(sheet, r.col1, n)[0] for n in rows]
        return [Rect(r.col1, n, r.col1, n) for n in rows] if all(names) and len(set(names)) == len(names) else [r]


class _Spans:
    """Row intervals of one column with a weight each: how much weight touches a run of rows."""

    def __init__(self, spans: list[tuple[int, int, int]]) -> None:
        by_start, by_end = sorted(spans), sorted(spans, key=lambda s: s[1])
        self.starts, self.ends = [s[0] for s in by_start], [s[1] for s in by_end]
        self.before, self.after = [0], [0]
        for s in by_start:
            self.before.append(self.before[-1] + s[2])
        for s in by_end:
            self.after.append(self.after[-1] + s[2])

    def touching(self, row1: int, row2: int) -> int:
        return self.before[bisect_right(self.starts, row2)] - self.after[bisect_left(self.ends, row1)]


class _Readers:
    """Who reads a cell: every area the formulas read, by column."""

    def __init__(self, columns: Mapping[str, list[int]]) -> None:
        self.columns = columns
        self.raw: dict[tuple[str, int], list[tuple[int, int, int]]] = {}
        self.spans: dict[tuple[str, int], _Spans] = {}

    def add(self, a: Area, weight: int) -> None:
        cols = self.columns.get(a.sheet, [])
        for c in cols[bisect_left(cols, a.col1):bisect_right(cols, a.col2)]:
            self.raw.setdefault((a.sheet, c), []).append((a.row1, a.row2, weight))

    def touching(self, sheet: str, r: Rect) -> int:
        return max((self.column(sheet, c).touching(r.row1, r.row2) for c in range(r.col1, r.col2 + 1)
                    if (sheet, c) in self.raw), default=0)

    def column(self, sheet: str, c: int) -> _Spans:
        if (sheet, c) not in self.spans:
            self.spans[(sheet, c)] = _Spans(self.raw[(sheet, c)])
        return self.spans[(sheet, c)]

    def unread(self, sheet: str, r: Rect) -> int:
        """How many cells of the rectangle nobody reads."""
        n = 0
        for c in range(r.col1, r.col2 + 1):
            if (sheet, c) not in self.raw:
                n += r.row2 - r.row1 + 1
                continue
            spans = self.column(sheet, c)
            if spans.touching(r.row1, r.row2):
                n += sum(1 for row in range(r.row1, r.row2 + 1) if not spans.touching(row, row))
            else:
                n += r.row2 - r.row1 + 1
        return n


def _groups(book: Workbook) -> list[Group]:
    form: dict[Key, str] = {}
    cells: dict[tuple[str, str], list[tuple[int, int]]] = {}
    for key, f in book.formulas.items():
        at = split(key[1])
        first = form.get(book.shared[key]) if key in book.shared else None
        text = first if first is not None and f != "=#REF!" else relative(f, *at)
        form[key] = text
        cells.setdefault((key[0], text), []).append(at)
    return [Group(sheet, rectangles(at), len(at)) for (sheet, _), at in cells.items()]


def _union(a: Area, b: Area) -> Area:
    return Area(a.sheet, min(a.col1, b.col1), min(a.row1, b.row1), max(a.col2, b.col2), max(a.row2, b.row2))


def _inside(a: Area, b: Area) -> bool:
    return a.sheet == b.sheet and b.col1 <= a.col1 and a.col2 <= b.col2 and b.row1 <= a.row1 and a.row2 <= b.row2


def _touches(a: Area, sheet: str, r: Rect) -> bool:
    return a.sheet == sheet and a.col1 <= r.col2 and r.col1 <= a.col2 and a.row1 <= r.row2 and r.row1 <= a.row2


def _corners(r: Rect) -> tuple[str, str]:
    return f"{column_letters(r.col1)}{r.row1}", f"{column_letters(r.col2)}{r.row2}"


def _number(v: object) -> bool:
    return isinstance(v, (int, float, datetime.date, datetime.time, datetime.timedelta)) and not isinstance(v, bool)


def _value(v: object) -> list[str]:
    """A value with its kind, for ``shown``: numbers are worded in each language."""
    if isinstance(v, bool):
        return ["bool", "TRUE" if v else "FALSE"]
    if isinstance(v, datetime.date):
        return ["date", v.isoformat()[:10]]
    if isinstance(v, (datetime.time, datetime.timedelta)):
        return ["none", ""]
    if isinstance(v, (int, float)):
        return ["num", plain(float(v))]
    text = _short(v) if isinstance(v, str) else ""
    return ["text", text] if text else ["none", ""]


def plain(v: float) -> str:
    """A number as a person would copy it: two decimals, four significant digits when it is smaller than one."""
    if not math.isfinite(v):
        return ""
    if abs(v) >= 1e15:
        return f"{v:.2e}"
    d = Decimal(v)
    if v == 0:
        return "0"
    places = 2 if abs(v) >= 1 else min(3 - math.floor(math.log10(abs(v))), 12)
    text = f"{d.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP):f}"
    text = text.rstrip("0").rstrip(".") if "." in text else text
    return "0" if text in ("-0", "") else text


def _moves(first: int, last: int, steps: int) -> int | None:
    """How far one side of an area goes for each cell of the block: 0, 1, or None when it follows no such rule."""
    return 0 if last == first else 1 if last - first == steps else None


def _run(lo: tuple[int, int], hi: tuple[int, int], steps: int, want: tuple[int, int]) -> tuple[int, int] | None:
    """The cells 0..steps of a block, along one direction, whose area touches ``want``. ``lo`` and ``hi`` are the two
    sides of the area, for the first and for the last cell."""
    a, b = _moves(lo[0], lo[1], steps), _moves(hi[0], hi[1], steps)
    start, end = 0, steps
    if a is None or b is None:
        return (0, steps) if min(lo) <= want[1] and max(hi) >= want[0] else None
    if a:
        end = min(end, want[1] - lo[0])
    elif lo[0] > want[1]:
        return None
    if b:
        start = max(start, want[0] - hi[0])
    elif hi[0] < want[0]:
        return None
    return (start, end) if start <= end else None


def _covered(boxes: list[tuple[tuple[int, int], tuple[int, int]]]) -> int:
    """How many cells a few rectangles cover together."""
    if len(boxes) == 1:
        (a, b), (c, d) = boxes[0]
        return (b - a + 1) * (d - c + 1)
    xs = sorted({x for (a, b), _ in boxes for x in (a, b + 1)})
    ys = sorted({y for _, (c, d) in boxes for y in (c, d + 1)})
    return sum((x2 - x1) * (y2 - y1) for x1, x2 in zip(xs, xs[1:], strict=False)
               for y1, y2 in zip(ys, ys[1:], strict=False)
               if any(a <= x1 <= b and c <= y1 <= d for (a, b), (c, d) in boxes))


#: a block of formulas and, for one sheet, the areas its first and its last cell read
Use = tuple[Rect, list[tuple[Area, Area]]]


def _users(uses: Iterable[Use], r: Rect) -> int:
    """How many formulas read at least one cell of ``r``."""
    n = 0
    for block, pairs in uses:
        boxes = []
        for a, b in pairs:
            if min(a.col1, b.col1) > r.col2 or max(a.col2, b.col2) < r.col1 or min(a.row1, b.row1) > r.row2 or (
                    max(a.row2, b.row2) < r.row1):
                continue
            x = _run((a.col1, b.col1), (a.col2, b.col2), block.col2 - block.col1, (r.col1, r.col2))
            y = _run((a.row1, b.row1), (a.row2, b.row2), block.row2 - block.row1, (r.row1, r.row2))
            if x and y:
                boxes.append((x, y))
        if boxes:
            n += _covered(boxes[:20])
    return n


def explain(book: Workbook, file: str = "") -> dict[str, Any]:
    """The facts of the guide, as plain JSON types and with no language in them."""
    titles, labels, follower = book.titles, Labels(book), Follower(book)
    checks = {s for s in titles if _CHECKS.search(s)}
    groups = _groups(book)
    counts: dict[str, list[int]] = {s: [0, 0, 0] for s in titles}                # formulas, numbers, texts
    typed: dict[str, list[tuple[int, int]]] = {}
    choices: dict[str, list[tuple[int, int]]] = {}
    columns: dict[str, set[int]] = {}
    for key, v in book.values.items():
        if key in book.formulas or v is None or v == "" or key[0] not in counts:
            continue
        at = split(key[1])
        columns.setdefault(key[0], set()).add(at[0])
        if _number(v):
            counts[key[0]][1] += 1
            typed.setdefault(key[0], []).append(at)
        else:
            counts[key[0]][2] += 1
    for g in groups:
        counts.setdefault(g.sheet, [0, 0, 0])[0] += g.cells
        for r in g.rects:
            columns.setdefault(g.sheet, set()).update(range(r.col1, r.col2 + 1))
    readers = _Readers({s: sorted(c) for s, c in columns.items()})
    own: dict[int, _Readers] = {}
    links: dict[tuple[str, str], int] = {}
    uses: dict[str, list[Use]] = {}
    lost = outside = 0
    for i, g in enumerate(groups):
        targets: set[str] = set()
        complete = True
        for r in g.rects:
            first, last = _corners(r)
            here = follower.reads(book.formulas[(g.sheet, first)], (g.sheet, first))
            areas, complete = here.areas, complete and here.complete
            pairs = [(a, a) for a in areas]
            if first != last:
                there = follower.reads(book.formulas[(g.sheet, last)], (g.sheet, last)).areas
                pairs = (list(zip(areas, there, strict=True))
                         if [a.sheet for a in areas] == [a.sheet for a in there] else [(a, a) for a in areas + there])
                areas = [_union(a, b) for a, b in pairs]
            if g.sheet not in checks:
                for s in dict.fromkeys(a.sheet for a in areas):
                    uses.setdefault(s, []).append((r, list(dict.fromkeys(p for p in pairs if p[0].sheet == s))))
            unique = list(dict.fromkeys(areas))
            kept = ([a for a in unique if not any(b != a and _inside(a, b) for b in unique)] if len(unique) <= 40
                    else unique)
            for a in kept:
                targets.add(a.sheet)
                if g.sheet in checks:
                    continue
                if g.cells > 1 and _touches(a, g.sheet, r):      # a running series reads itself: not a reader
                    own.setdefault(i, _Readers(readers.columns)).add(a, r.cells)
                    if a.col1 == a.col2 and a.row1 == a.row2:
                        continue
                else:
                    readers.add(a, r.cells)
                if a.col1 == a.col2 and a.row1 == a.row2 and a.sheet in counts:
                    key = (a.sheet, f"{column_letters(a.col1)}{a.row1}")
                    beside = a.sheet == g.sheet and (r.col1 <= a.col1 <= r.col2 or r.row1 <= a.row1 <= r.row2)
                    if (key not in book.formulas and isinstance(book.values.get(key), (str, bool))
                            and book.values.get(key) != "" and not beside):
                        choices.setdefault(a.sheet, []).append((a.col1, a.row1))
        for s in targets - {g.sheet}:
            if s in counts:
                links[(g.sheet, s)] = links.get((g.sheet, s), 0) + g.cells
        lost += 0 if complete else g.cells
        outside += g.cells if re.search(r"\[\d+\]", book.formulas[(g.sheet, _corners(g.rects[0])[0])]) else 0
    selves = [(groups[i], x) for i, x in own.items()]

    def used(sheet: str, r: Rect) -> int:
        return readers.touching(sheet, r) + sum(x.touching(sheet, r) for g, x in selves[:200] if g.sheet == sheet)

    # what is typed in
    data: list[tuple[int, str, Rect]] = []
    idle = 0
    for s in titles:
        if s in checks:
            continue
        filled = {split(c) for (sheet, c) in book.formulas if sheet == s} if s in typed else set()
        blocks = [y for r in rectangles(typed.get(s, []), _GAP) for x in _without(r, filled, book.values, s)
                  for y in labels.one_by_one(s, x)]
        blocks += [Rect(c, r, c, r) for c, r in dict.fromkeys(choices.get(s, []))]
        for r in blocks:
            n = used(s, r)
            if n:
                data.append((n, s, r))
            else:
                idle += _filled(r, book.values, s)
    data.sort(key=lambda x: -x[0])               # an upper bound; the exact count only for those it puts first
    listed: list[dict[str, Any]] = [{
               "sheet": titles[s], "cells": r.ref, "n": _filled(r, book.values, s), "label": labels.of(s, r),
               "used": _users(uses.get(s, []), r),
               "value": _value(book.values.get((s, _corners(r)[0]))) if r.cells == 1 else ["none", ""]}
              for _, s, r in data[:2 * INPUTS]]
    inputs = sorted((x for x in listed if x["used"]), key=lambda x: -x["used"])

    # the calculations, and those nobody reads
    order = {s: i for i, s in enumerate(titles)}
    shown = sorted((g for g in groups if g.sheet not in checks and g.sheet in order),
                   key=lambda g: (order[g.sheet], -g.cells, g.rects[0].order))
    steps: list[Group] = []
    per: dict[str, int] = {}
    left_out: dict[str, int] = {}
    ends: list[tuple[Group, Rect]] = []
    others = [(g, x) for g, x in selves if g.sheet not in checks][:200]
    for g in shown:
        r = g.rects[0]
        # read by nobody, or at most in half of its cells (the totals of twelve months, of which one goes on)
        free = [r for r in g.rects[:50] if 2 * readers.unread(g.sheet, r) > r.cells
                and not any(o is not g and x.touching(g.sheet, r) for o, x in others)]
        if free:
            ends.append((g, free[0]))
        if per.get(g.sheet, 0) < STEPS_PER_SHEET and len(steps) < STEPS:
            per[g.sheet] = per.get(g.sheet, 0) + 1
            steps.append(g)
        else:
            left_out[g.sheet] = left_out.get(g.sheet, 0) + 1
    steps.sort(key=lambda g: (order[g.sheet], min(r.order for r in g.rects)))
    ends.sort(key=lambda x: (x[1].cells > 1, x[1].cells, -order[x[0].sheet], x[1].order))

    def step(g: Group, r: Rect, whole: bool = False) -> dict[str, Any]:
        aside = 0
        if whole and len(g.rects) > 1:           # a block with a few holes is told as one block
            box = Rect(min(x.col1 for x in g.rects), min(x.row1 for x in g.rects),
                       max(x.col2 for x in g.rects), max(x.row2 for x in g.rects))
            if 5 * g.cells >= 4 * box.cells and any((x.col1, x.row1) == (box.col1, box.row1) for x in g.rects):
                r, aside = box, box.cells - g.cells
        first = _corners(r)[0]
        formula = book.formulas[(g.sheet, first)]
        refs: list[list[Any]] = []

        def name(m: re.Match[str]) -> list[Any]:
            node = _name(m, g.sheet, r, labels, titles)
            if node not in refs:
                refs.append(node)
            return node
        said = tree(formula, name)
        if said is None:
            from .refs import found
            refs = []
            for m in found(formula):
                name(m)
        return {"sheet": titles[g.sheet], "cells": r.ref, "aside": aside,
                "more": 0 if aside else len(g.rects) - 1, "n": g.cells,
                "label": labels.of(g.sheet, r), "formula": formula, "tree": said, "reads": refs[:6],
                "value": _value(book.values.get((g.sheet, first))) if r.cells == 1 else ["none", ""]}

    sheets = []
    for s, title in titles.items():
        f, n, t = counts[s]
        reads = [titles[b] for a, b in sorted(links, key=lambda x: order[x[1]]) if a == s]
        read_by = [titles[a] for a, b in sorted(links, key=lambda x: order[x[0]]) if b == s]
        role = ("checks" if s in checks and f else "empty" if not f + n + t else
                ("calc" if [a for a in read_by if a.upper() not in checks] else "results" if reads else "both") if f
                else "notes" if not n and not read_by else "data" if read_by else "apart")
        sheets.append({"name": title, "role": role, "hidden": title in book.hidden, "formulas": f, "numbers": n,
                       "texts": t, "reads": reads, "readBy": read_by, "left": left_out.get(s, 0)})
    return {"file": file, "formulas": len(book.formulas), "distinct": len(groups), "sheets": sheets,
            "links": [[titles[a], titles[b], n] for (a, b), n in sorted(
                links.items(), key=lambda x: (order[x[0][0]], order[x[0][1]]))],
            "inputs": inputs[:INPUTS], "inputsMore": max(0, len(data) - INPUTS),
            "steps": [step(g, g.rects[0], True) for g in steps],
            "results": [step(g, r) for g, r in ends[:RESULTS]], "resultsMore": max(0, len(ends) - RESULTS),
            "idle": idle, "lost": lost, "outside": outside}


def _filled(r: Rect, values: Mapping[Key, object], sheet: str) -> int:
    """How many cells of the rectangle hold something."""
    return sum(1 for c in range(r.col1, r.col2 + 1) for row in range(r.row1, r.row2 + 1)
               if values.get((sheet, f"{column_letters(c)}{row}")) not in (None, ""))


def _without(r: Rect, filled: set[tuple[int, int]], values: Mapping[Key, object], sheet: str) -> list[Rect]:
    """A column of data whose gaps were closed, opened again where a gap holds a formula or a text."""
    if r.cells == 1:
        return [r]
    out: list[Rect] = []
    for c in range(r.col1, r.col2 + 1):
        start = end = 0
        for row in range(r.row1, r.row2 + 1):
            v = values.get((sheet, f"{column_letters(c)}{row}"))
            if (c, row) in filled or (v is not None and v != "" and not _number(v)):
                if start:
                    out.append(Rect(c, start, c, end))
                start = 0
            elif v is not None and v != "":
                start, end = start or row, row
        if start:
            out.append(Rect(c, start, c, end))
    joined: list[Rect] = []
    for x in sorted(out, key=lambda x: (x.row1, x.row2, x.col1)):
        if joined and (joined[-1].row1, joined[-1].row2, joined[-1].col2) == (x.row1, x.row2, x.col1 - 1):
            joined[-1].col2 = x.col1
        else:
            joined.append(x)
    return joined


def _name(m: re.Match[str], sheet: str, r: Rect, labels: Labels, titles: Mapping[str, str]) -> list[Any]:
    """What a reference of the formula in the first cell of ``r`` stands for, over the whole block."""
    text = m[0].rpartition("!")[2].replace("$", "")
    a = area_of(m, sheet)
    if a is None:
        return ["ref", "outside", text, ""]
    other = "" if a.sheet == sheet else titles.get(a.sheet, a.sheet)
    if ":" in a.sheet or (other and a.sheet not in titles):
        return ["ref", "cells", text, other]
    down, across = r.row2 - r.row1, r.col2 - r.col1
    b = m["b"] or m["a"]

    def moves(corner: str) -> tuple[int, int]:
        fixed_row = "$" in corner[1:] or not corner[-1].isdigit() or corner.lstrip("$").isdigit() and corner[0] == "$"
        fixed_col = corner[0] == "$" or corner[-1:].isdigit() and corner.lstrip("$").isdigit()
        return (0 if fixed_col else across), (0 if fixed_row else down)
    (c1, r1), (c2, r2) = moves(m["a"]), moves(b)
    whole = Rect(a.col1, a.row1, a.col2 + max(c1, c2), min(a.row2 + max(r1, r2), MAX_ROW))
    if not other:
        single = a.col1 == a.col2 and a.row1 == a.row2
        if single and down and r1 and a.col1 == r.col1 and (c1 or not across) and a.row1 == r.row1 - 1:
            return ["ref", "above", "", ""]
        if single and across and c1 and a.row1 == r.row1 and (r1 or not down) and a.col1 == r.col1 - 1:
            return ["ref", "left", "", ""]
        if across and c1 and a.col1 == a.col2 == r.col1 and a.row1 < a.row2 < r.row1 <= a.row2 + 2:
            return ["ref", "up", str(a.row2 - a.row1 + 1), ""]
    own = (not other and r.row1 <= a.row1 <= r.row2, not other and r.col1 <= a.col1 <= r.col2)
    label = labels.of(a.sheet, whole, own)
    if label:
        # a whole column read from inside its own rows: not the cell beside the formula, which has the same label
        column = down and not r1 and not r2 and a.col1 == a.col2 and a.row1 <= r.row1 and r.row2 <= a.row2
        return ["ref", "column" if column and not other else "label", label, other]
    if down and r1 and own[0] and a.row1 == a.row2 == r.row1:
        first, last = column_letters(a.col1), column_letters(a.col2)
        return ["ref", "row", first, ""] if first == last else ["ref", "rows", f"{first}–{last}", ""]
    return ["ref", "cells", text, other]


# --- in words -------------------------------------------------------------------------------------------------------

def shown(value: list[str], lang: str) -> str:
    kind, text = value
    if kind != "num" or "e" in text:
        return number(text, lang) if kind == "num" else text
    whole, _, decimals = text.lstrip("-").partition(".")
    comma, point = (".", ",") if lang == "it" else (",", ".")
    whole = re.sub(r"(?<=\d)(?=(\d{3})+$)", comma, whole)
    return ("−" if text[0] == "-" else "") + whole + (point + decimals if decimals else "")


def _count(n: int, lang: str) -> str:
    return shown(["num", str(n)], lang)


def _n(t: Mapping[str, Any], key: str, n: int, lang: str) -> str:
    return fill(t[key][0 if n == 1 else 1], _count(n, lang))


def sentence(s: Mapping[str, Any], lang: str) -> str:
    """What a calculation does; when it is too long to say, what it reads."""
    if s["tree"] is not None:
        text = say(s["tree"], lang)
        if len(text) <= LONGEST:
            return text[:1].upper() + text[1:]
    t = words()[lang]
    if not s["reads"]:
        return str(t["guide"]["long"])
    return fill(t["guide"]["longReads"], join([say(x, lang) for x in s["reads"]], t["and"]))


def document(g: Mapping[str, Any], lang: str = "en") -> list[Block]:
    """The guide as a list of headings, paragraphs and tables in one language."""
    t = words()[lang]["guide"]
    many = len(g["sheets"]) > 1

    def where(x: Mapping[str, Any]) -> str:
        more = " " + _n(t, "more", x["more"], lang) if x.get("more") else ""
        more = " " + _n(t, "aside", x["aside"], lang) if x.get("aside") else more
        return (f"{x['sheet']}, " if many else "") + str(x["cells"]) + more

    def label(x: Mapping[str, Any]) -> str:
        return str(x["label"] or t["unnamed"])

    def value(x: Mapping[str, Any]) -> str:
        return shown(x["value"], lang) or ("–" if x["n"] == 1 else _n(t, "cells", x["n"], lang))

    out: list[Block] = [["title", fill(t["title"], g["file"])]]
    if not g["formulas"]:
        out.append(["p", fill(t["noFormulas"], _n(t, "sheets", len(g["sheets"]), lang))])
    else:
        out.append(["p", fill(t["intro" if g["distinct"] < g["formulas"] else "introAll"],
                              _n(t, "sheets", len(g["sheets"]), lang), _n(t, "formulas", g["formulas"], lang),
                              _n(t, "distinct", g["distinct"], lang))])
    out.append(["h", t["sheetsTitle"]])
    rows: list[list[Cell]] = []
    for s in g["sheets"]:
        parts = [_n(t, k, s[k], lang) for k in ("formulas", "numbers", "texts") if s[k]]
        rows.append([s["name"] + (f" ({t['hidden']})" if s["hidden"] else ""), t["roles"][s["role"]],
                     ", ".join(parts) or "–", ", ".join(s["reads"]) or "–"])
    out.append(["table", t["sheetsHead"], rows])
    if g["links"]:
        out.append(["map", chart(g, t), t["mapNote"]])
    if g["inputs"]:
        out += [["h", t["inputsTitle"]], ["p", t["inputsNote"]],
                ["table", t["inputsHead"], [[label(x), where(x), value(x),
                                             _n(t, "formulas", x["used"], lang)] for x in g["inputs"]]]]
        if g["inputsMore"]:
            out.append(["p", _n(t, "inputsMore", g["inputsMore"], lang)])
    if g["steps"]:
        out += [["h", t["stepsTitle"]], ["p", t["stepsNote"]],
                ["table", t["stepsHead"], [[label(x), where(x), sentence(x, lang), ["code", x["formula"]]]
                                           for x in g["steps"]]]]
        left = sum(s["left"] for s in g["sheets"])
        if left:
            out.append(["p", _n(t, "stepsMore", left, lang)])
    if g["results"]:
        out += [["h", t["resultsTitle"]], ["p", t["resultsNote"]],
                ["table", t["resultsHead"], [[label(x), where(x), value(x),
                                              sentence(x, lang)] for x in g["results"]]]]
        if g["resultsMore"]:
            out.append(["p", _n(t, "resultsMore", g["resultsMore"], lang)])
    notes = [_n(t, k, g[k], lang) for k in ("idle", "outside", "lost") if g[k] and g["formulas"]]
    if notes:
        out += [["h", t["notesTitle"]], ["list", notes]]
    out.append(["small", t["how"]])
    return out


def chart(g: Mapping[str, Any], t: Mapping[str, Any]) -> str:
    """Which sheet reads which, as an SVG: data on the left, results on the right. At most 24 sheets are drawn."""
    linked = {x for a, b, _ in g["links"] for x in (a, b)}
    names = [s["name"] for s in g["sheets"] if s["name"] in linked][:24]
    roles = {s["name"]: s["role"] for s in g["sheets"]}
    links = [(a, b) for a, b, _ in g["links"] if a in names and b in names]
    level = dict.fromkeys(names, 0)
    for _ in names:                              # as many rounds as sheets: two that read each other stop there
        for a, b in links:
            if level[a] <= level[b] < len(names) - 1 and (b, a) not in links:
                level[a] = level[b] + 1
    ranks = sorted(set(level.values()))
    place: dict[str, tuple[int, int]] = {}
    tall = max(sum(1 for n in names if level[n] == k) for k in ranks) if ranks else 0
    for x, k in enumerate(ranks):
        column = [n for n in names if level[n] == k]
        for y, n in enumerate(column):
            place[n] = (10 + x * 220, 10 + y * 56 + (tall - len(column)) * 28)
    width, height = 20 + len(ranks) * 220 - 60, 20 + tall * 56 - 16
    out = [f'<svg class="flow" viewBox="0 0 {width} {height}" width="{width}" height="{height}" role="img" '
           f'style="max-width:max(100%,{width * 3 // 4}px);height:auto" aria-label="{escape(t["mapAlt"])}" '
           'xmlns="http://www.w3.org/2000/svg">']
    for a, b in links:
        (x2, y2), (x1, y1) = place[a], place[b]
        if x1 < x2:
            out.append(f'<path class="link" d="M{x1 + 160} {y1 + 20}C{x1 + 190} {y1 + 20} {x2 - 30} {y2 + 20} '
                       f'{x2} {y2 + 20}"/>')
        else:                                    # two sheets that read each other, one above the other
            out.append(f'<path class="link" d="M{x1 + 80} {y1 + 20}L{x2 + 80} {y2 + 20}"/>')
    for n in names:
        x, y = place[n]
        short = n if len(n) <= 19 else n[:18] + "…"
        out.append(f'<g class="sheet is-{roles[n]}"><title>{escape(n)}</title><rect x="{x}" y="{y}" width="160" '
                   f'height="40" rx="8"/><text x="{x + 80}" y="{y + 25}" text-anchor="middle">'
                   f'{escape(short)}</text></g>')
    return "".join(out) + "</svg>"


def markdown(doc: Iterable[Block]) -> str:
    def cell(c: Cell) -> str:
        if isinstance(c, list):
            return "`" + c[1].replace("|", "\\|").replace("`", "'").replace("\n", " ") + "`"
        return c.replace("<", "&lt;").replace("|", "\\|")
    out = []
    for kind, *rest in doc:
        if kind == "title":
            out.append(f"# {cell(rest[0])}")
        elif kind == "h":
            out.append(f"## {rest[0]}")
        elif kind == "table":
            rows = [rest[0], ["---"] * len(rest[0]), *([cell(c) for c in r] for r in rest[1])]
            out.append("\n".join(f"| {' | '.join(r)} |" for r in rows))
        elif kind == "list":
            out.append("\n".join(f"- {x}" for x in rest[0]))
        elif kind != "map":
            out.append(rest[0])
    return "\n\n".join(out) + "\n"


def body(doc: Iterable[Block]) -> str:
    """The guide as HTML, without the page around it: the demo shows it, ``html`` wraps it in a file."""
    def cell(c: Cell, head: str) -> str:
        text = f"<code>{escape(c[1])}</code>" if isinstance(c, list) else escape(c)
        return f'<td data-h="{escape(head)}">{text}</td>'            # a narrow screen shows each row as a card
    tags = {"title": "h1", "h": "h2", "p": "p"}
    out = []
    for kind, *rest in doc:
        if kind == "map":
            out.append(f'<p>{escape(rest[1])}</p>\n<div class="wide">{rest[0]}</div>')
        elif kind == "table":
            head = "".join(f'<th scope="col">{escape(h)}</th>' for h in rest[0])
            rows = "".join(f"<tr>{''.join(cell(c, h) for c, h in zip(r, rest[0], strict=True))}</tr>" for r in rest[1])
            out.append(f'<div class="wide"><table><thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table></div>')
        elif kind == "list":
            out.append(f"<ul>{''.join(f'<li>{escape(x)}</li>' for x in rest[0])}</ul>")
        elif kind == "small":
            out.append(f'<p class="small">{escape(rest[0])}</p>')
        else:
            out.append(f"<{tags[kind]}>{escape(rest[0])}</{tags[kind]}>")
    return "\n".join(out)


def html(doc: list[Block], lang: str = "en") -> str:
    """The guide as one file that opens anywhere, offline."""
    return (f'<!DOCTYPE html>\n<html lang="{lang}">\n<head>\n<meta charset="utf-8">\n'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f"<title>{escape(doc[0][1])}</title>\n"
            f"<style>{words()['css']}</style>\n</head>\n<body>\n<main>\n{body(doc)}\n</main>\n</body>\n</html>\n")


def guide(path: Path, lang: str = "en") -> list[Block]:
    """The guide to a file."""
    return document(explain(read(path), Path(path).name), lang)
