"""
The Reconciliation sheet and the check that reads it.

The sheet has one row per figure from ``first_row``: an item label, the value Python computed, a live
formula pointing at the cell that should equal it, and a match column that says whether they agree.
``check`` fails when any match cell is not the agreed word, or when any cell anywhere in the workbook
holds a formula error.
"""
from collections.abc import Mapping
from dataclasses import dataclass, field

# Cell values keyed by (SHEET NAME IN UPPER CASE, "A1"), as the evaluate module returns them.
Values = Mapping[tuple[str, str], object]

ERRORS = ("#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "Err:")


@dataclass(frozen=True)
class Layout:
    sheet: str = "Reconciliation"
    first_row: int = 7
    area_col: str = "A"
    item_col: str = "B"
    python_col: str = "D"
    workbook_col: str = "E"
    match_col: str = "G"
    summary_cell: str = "B3"
    yes: str = "Yes"


@dataclass
class Report:
    checks: int
    formula_errors: list[tuple[str, str, object]] = field(default_factory=list)
    mismatches: list[tuple[object, ...]] = field(default_factory=list)
    summary: object = None

    @property
    def ok(self) -> bool:
        return self.checks > 0 and not self.formula_errors and not self.mismatches

    def print(self) -> None:
        for s, r, v in self.formula_errors[:20]:
            print(f"::error::formula error {v} at {s}!{r}")
        for m in self.mismatches[:30]:
            print("::error::mismatch", m)
        print(f"formula errors: {len(self.formula_errors)}")
        print(f"reconciliation: {self.checks - len(self.mismatches)} of {self.checks} match")
        print(f"summary cell: {self.summary}")

    def markdown(self, name: str = "workbook") -> str:
        """The result as Markdown, for a CI job summary or a pull request comment."""
        head = (f"### ✅ {name}: all {self.checks:,} checks match" if self.ok else
                f"### ❌ {name}: {len(self.mismatches):,} of {self.checks:,} checks do not match, "
                f"{len(self.formula_errors):,} formula errors")
        lines = [head, ""]
        if self.mismatches:
            lines += ["| Area | Item | Python | Workbook |", "|---|---|---:|---:|"]
            lines += ["| " + " | ".join(_cell(v) for v in m) + " |" for m in self.mismatches[:50]]
            lines.append("")
        if self.formula_errors:
            lines += ["| Sheet | Cell | Error |", "|---|---|---|"]
            lines += [f"| {_cell(s)} | {r} | {_cell(v)} |" for s, r, v in self.formula_errors[:50]]
            lines.append("")
        return "\n".join(lines)


def _cell(v: object) -> str:
    return "" if v is None else str(v).replace("|", "\\|").replace("\n", " ")


DEFAULT = Layout()


def labelled_rows(values: Values, layout: Layout = DEFAULT) -> list[int]:
    """Row numbers of the Reconciliation sheet that carry an item label, from ``first_row`` down."""
    s, col = layout.sheet.upper(), layout.item_col
    rows = {int(ref[len(col):]) for (sheet, ref) in values
            if sheet == s and ref.startswith(col) and ref[len(col):].isdigit()}
    return sorted(r for r in rows if r >= layout.first_row)


def count_checks(values: Values, layout: Layout = DEFAULT) -> int:
    """Rows of the Reconciliation sheet that carry an item label."""
    return len(labelled_rows(values, layout))


def check(values: Values, n_checks: int | None = None, layout: Layout = DEFAULT) -> Report:
    """Every formula error in the workbook, and every reconciliation row that does not match.

    Without ``n_checks`` the rows checked are the labelled ones, so a blank row inside the sheet is skipped
    rather than reported. With ``n_checks`` they are that many consecutive rows from ``first_row``: use it
    when the build knows how many checks it wrote, so a missing row is a failure too."""
    s = layout.sheet.upper()

    def get(ref: str) -> object:
        return values.get((s, ref))

    rows = labelled_rows(values, layout) if n_checks is None else list(range(layout.first_row,
                                                                               layout.first_row + n_checks))
    errors = [(sh, r, v) for (sh, r), v in values.items()
              if not isinstance(v, (int, float)) and str(v).startswith(ERRORS)]
    mismatches: list[tuple[object, ...]] = []
    for row in rows:
        if get(f"{layout.match_col}{row}") != layout.yes:
            mismatches.append(tuple(get(f"{c}{row}") for c in (layout.area_col, layout.item_col, layout.python_col,
                                                                  layout.workbook_col)))
    return Report(checks=len(rows), formula_errors=errors, mismatches=mismatches, summary=get(layout.summary_cell))
