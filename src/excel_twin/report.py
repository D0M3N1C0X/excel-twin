"""
A lint report as one HTML file, to send to whoever owns the workbook: the likely mistakes with the formula each cell
should probably hold, a map of every sheet, and the numbers typed inside formulas. It needs nothing installed to read,
loads nothing from outside itself, works offline and prints.

    excel-twin lint model.xlsx --html report.html [--lang it]

The browser demo writes the same file from the same template (``report.html`` in this package, copied to web/), with
data built the same way (``reportData`` in web/engine.js); CI checks that the two agree on a fixture.
"""
from __future__ import annotations

import json
from collections.abc import Mapping
from importlib import resources
from pathlib import Path
from typing import Any

from . import __version__
from .lint import MISTAKES, Finding, Lint, Values, _is_number, _shown, read, split
from .lint import lint as run_lint

#: Map colours, in this order: index 0 is drawn last and never thinner than four pixels.
CELL_KINDS = ("mistake", "note", "formula", "number", "text")
PLACEHOLDER = "__EXCEL_TWIN_REPORT__"


def template() -> str:
    return resources.files("excel_twin").joinpath("report.html").read_text(encoding="utf-8")


def _here(f: Finding, values: Values, formulas: Mapping[tuple[str, str], str]) -> str:
    if f.kind == "pasted":
        return _shown(values.get((f.sheet, f.cell)))
    return formulas.get((f.sheet, f.cell), "")


def data(found: Lint, formulas: Mapping[tuple[str, str], str], values: Values, file: str,
         lang: str = "en") -> dict[str, Any]:
    """The report's content, as plain JSON types and in a fixed order, so the page and the package write the same
    bytes for the same workbook."""
    names = found.sheet_names
    marks: dict[tuple[str, str], int] = {}
    for x in found.findings:
        k = (x.sheet, x.cell)
        marks[k] = 0 if x.kind in MISTAKES else marks.get(k, 1)
        marks.update({(x.sheet, c): 0 for c in x.copies})
    cells: dict[str, dict[tuple[int, int], int]] = {}
    for k, v in values.items():
        if k not in formulas and v is not None and v != "":
            cells.setdefault(k[0], {})[split(k[1])[::-1]] = marks.get(k, 3 if _is_number(v) else 4)
    for k in formulas:
        cells.setdefault(k[0], {})[split(k[1])[::-1]] = marks.get(k, 2)
    order = list(names) + sorted(s for s in cells if s not in names)
    sheets = []
    for s in order:
        grid = cells.get(s)
        if not grid:
            continue
        runs: list[list[int]] = []
        for (r, c), kind in sorted(grid.items()):
            last = runs[-1] if runs else None
            if last and last[0] == r and last[1] + last[2] == c and last[3] == kind:
                last[2] += 1
            else:
                runs.append([r, c, 1, kind])
        sheets.append({"name": names.get(s, s), "rows": max(r for r, _ in grid), "cols": max(c for _, c in grid),
                       "mistakes": sum(1 for x in found.mistakes if x.sheet == s),
                       "notes": sum(1 for x in found.notes if x.sheet == s), "runs": runs})
    findings = [{"sheet": names.get(x.sheet, x.sheet), "cell": x.cell, "kind": x.kind, "axis": x.axis,
                 "here": _here(x, values, formulas), "other": x.other,
                 "left": x.detail.rpartition(" leaves out ")[2] if x.kind == "short_total" else "",
                 "value": str(values.get((x.sheet, x.cell), "")) if x.kind == "error" else "", "fix": x.fix,
                 "copies": len(x.copies)}
                for x in found.mistakes]
    groups = [{"sheet": names.get(s, s), "cells": c, "n": n, "typed": typed, "formula": f}
              for s, c, n, typed, f in found.note_groups()]
    return {"file": file, "lang": lang, "version": __version__, "formulas": found.formulas,
            "mistakes": len(found.mistakes), "notes": len(found.notes), "inherited": found.inherited,
            "sheets": sheets, "findings": findings, "groups": groups}


def dumps(content: dict[str, Any]) -> str:
    """JSON that is safe inside a script element: no "<" can close it, and no line separator breaks old parsers."""
    text = json.dumps(content, ensure_ascii=False, separators=(",", ":"))
    return text.replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")


def html(content: dict[str, Any]) -> str:
    page = template()
    assert page.count(PLACEHOLDER) == 1
    return page.replace(PLACEHOLDER, dumps(content))


def build(path: Path, lang: str = "en") -> tuple[Lint, str]:
    """Lint a workbook and write its report: (the lint, the page)."""
    formulas, values, names = read(path)
    found = run_lint(formulas, values, names)
    return found, html(data(found, formulas, values, path.name, lang))
