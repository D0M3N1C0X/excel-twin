"""
Write the Reconciliation sheet from Python, next to the model the workbook already holds.

    import excel_twin as et
    from openpyxl import load_workbook

    wb = load_workbook("model.xlsx")
    rec = et.Reconciliation()
    rec.add("Model!B3", revenue, item="Revenue")          # the value Python computed for that cell
    rec.add("'P&L'!C12", margin, item="Margin", area="P&L")
    rec.write(wb)                                         # adds the sheet, or replaces it
    wb.save("model.xlsx")

A pandas table written with ``DataFrame.to_excel`` is checked in one line, cell by cell:

    frame.to_excel(writer, sheet_name="Summary", startrow=2, startcol=1)
    rec.add_frame(frame, "Summary!B3")                    # the cell to_excel started at

Each row holds the Python value as a constant and a live formula pointing at the cell, so the comparison happens in
the spreadsheet itself: a reviewer who opens the file sees it, and ``excel_twin.check`` reads the result.
"""
import math
from collections.abc import Iterable
from dataclasses import dataclass, field
from typing import TYPE_CHECKING

from .coverage import column_letters, column_number
from .reconcile import DEFAULT, Layout

if TYPE_CHECKING:  # pragma: no cover
    from openpyxl import Workbook


@dataclass(frozen=True)
class Row:
    ref: str            # "Sheet!A1", or "'Sheet name'!A1"
    value: object       # the value Python computed: a number, a string, a bool or None
    item: str
    area: str


@dataclass
class Reconciliation:
    """The rows to check. ``tolerance`` is relative: numbers match when they differ by at most
    ``tolerance * max(1, |python value|)``."""
    layout: Layout = DEFAULT
    tolerance: float = 1e-9
    title: str = "Reconciliation: workbook formulas against the Python model"
    note: str = "Column D holds the values Python computed; column E is a live formula pointing at the cell."
    no: str = "No"
    rows: list[Row] = field(default_factory=list)

    def add(self, ref: str, value: object, item: str | None = None, area: str | None = None) -> "Reconciliation":
        """Check that the cell ``ref`` equals ``value``. The item label defaults to the reference."""
        if "!" not in ref:
            raise ValueError(f"name the sheet: {ref!r} should look like 'Sheet!A1'")
        if hasattr(value, "item") and callable(value.item):
            value = value.item()                          # a NumPy scalar, as pandas hands them out
        if not isinstance(value, (int, float, str, bool)) and value is not None:
            raise TypeError(f"{ref}: {type(value).__name__} is not a value a cell can hold")
        sheet = ref.rsplit("!", 1)[0].strip("'").replace("''", "'")
        self.rows.append(Row(ref, value, item or ref, area or sheet))
        return self

    def add_frame(self, frame: object, at: str, *, index: bool = True, header: bool = True,
                  area: str | None = None) -> "Reconciliation":
        """Check every value of a pandas DataFrame written to the workbook with its top-left cell at ``at``, as
        ``DataFrame.to_excel(startrow=..., startcol=...)`` lays it out: with ``header``, one row of column names
        first; with ``index``, the row labels in the first column. Each row is labelled "row label · column". Empty
        and NaN cells are skipped, since they leave the workbook cell empty."""
        sheet, _, corner = at.rpartition("!")
        letters = corner.lstrip("$").rstrip("0123456789").replace("$", "")
        digits = corner[len(corner.rstrip("0123456789")):]
        if not sheet or not letters or not digits:
            raise ValueError(f"name the top-left cell with its sheet: {at!r} should look like 'Sheet!A1'")
        rows, cols = getattr(frame, "index", None), getattr(frame, "columns", None)
        if rows is None or cols is None or not hasattr(frame, "iat"):
            raise TypeError("add_frame takes a pandas DataFrame")
        if getattr(rows, "nlevels", 1) > 1 or getattr(cols, "nlevels", 1) > 1:
            raise ValueError("a MultiIndex is written over several rows or columns: reset it first")
        r0 = int(digits) + (1 if header else 0)
        c0 = column_number(letters) + (1 if index else 0)
        iat = frame.iat
        for i, label in enumerate(rows):
            for j, name in enumerate(cols):
                value = iat[i, j]
                if value is None or type(value).__name__ in ("NAType", "NaTType") \
                        or (isinstance(value, float) and math.isnan(value)):
                    continue
                self.add(f"{sheet}!{column_letters(c0 + j)}{r0 + i}", value, item=f"{label} · {name}", area=area)
        return self

    def extend(self, rows: Iterable[tuple[str, object]]) -> "Reconciliation":
        for ref, value in rows:
            self.add(ref, value)
        return self

    def formulas(self, row: int) -> tuple[str, str]:
        """The difference and match formulas of one row, as the sheet holds them."""
        lay, d, e = self.layout, f"{self.layout.python_col}{row}", f"{self.layout.workbook_col}{row}"
        diff = f'=IF(AND(ISNUMBER({d}),ISNUMBER({e})),{e}-{d},"")'
        match = (f'=IF(AND({d}="",{e}=""),"{lay.yes}",IF(AND(ISNUMBER({d}),ISNUMBER({e})),'
                 f'IF(ABS({e}-{d})<={self.tolerance:G}*MAX(1,ABS({d})),"{lay.yes}","{self.no}"),'
                 f'IF({d}={e},"{lay.yes}","{self.no}")))')
        return diff, match

    def write(self, wb: "Workbook") -> int:
        """Add the sheet to ``wb`` (replacing one of the same name) and return the number of rows written."""
        from openpyxl.formatting.rule import CellIsRule
        from openpyxl.styles import Font, PatternFill

        if not self.rows:
            raise ValueError("nothing to reconcile: add at least one row")
        lay = self.layout
        if lay.sheet in wb.sheetnames:
            del wb[lay.sheet]
        ws = wb.create_sheet(lay.sheet)
        first, last = lay.first_row, lay.first_row + len(self.rows) - 1
        g, b = lay.match_col, lay.item_col
        ws["A1"], ws["A2"] = self.title, self.note
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"].font = Font(color="6E6E73")
        # counted from the matches: a row whose cell holds an error says neither Yes nor No
        matches, items = f'COUNTIF({g}{first}:{g}{last},"{lay.yes}")', f"COUNTA({b}{first}:{b}{last})"
        ws[lay.summary_cell] = (f'=IF({matches}={items},"All "&{items}&" checks match",'
                                f'{items}-{matches}&" of "&{items}&" checks do not match")')
        ws[lay.summary_cell].font = Font(bold=True, size=12)
        heads = {lay.area_col: "Area", lay.item_col: "Item", lay.python_col: "Python value",
                 lay.workbook_col: "Workbook value", "F": "Difference", lay.match_col: "Match"}
        for col, text in heads.items():
            cell = ws[f"{col}{first - 1}"]
            cell.value, cell.font = text, Font(bold=True)
        for r, row in enumerate(self.rows, start=first):
            ws[f"{lay.area_col}{r}"], ws[f"{lay.item_col}{r}"] = row.area, row.item
            ws[f"{lay.python_col}{r}"], ws[f"{lay.workbook_col}{r}"] = row.value, f"={row.ref}"
            ws[f"F{r}"], ws[f"{lay.match_col}{r}"] = self.formulas(r)
        for word, colour in ((lay.yes, "E6F4EA"), (self.no, "FDECEC")):
            ws.conditional_formatting.add(f"{g}{first}:{g}{last}", CellIsRule(  # type: ignore[no-untyped-call]
                operator="equal", formula=[f'"{word}"'], fill=PatternFill("solid", fgColor=colour)))
        for col, width in ((lay.area_col, 16), (lay.item_col, 44), (lay.python_col, 18), (lay.workbook_col, 18),
                           ("F", 14), (lay.match_col, 9)):
            ws.column_dimensions[col].width = width
        ws.freeze_panes = f"A{first}"
        return len(self.rows)
