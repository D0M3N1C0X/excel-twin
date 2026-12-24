"""excel-twin lint: the mistakes a workbook shows by itself. tests/fixtures/lint/mistakes.xlsx holds one of each, and
the look-alikes the rules must leave alone (a subtotal, a ratio under the figures it compares, a total of every row)."""
from __future__ import annotations

import importlib.util
import json
import zipfile
from pathlib import Path

import pytest

from excel_twin import lint
from excel_twin.cli import main

LINT = Path(__file__).parent / "fixtures" / "lint"
BOOK = LINT / "mistakes.xlsx"


def test_fixture_matches_its_generator() -> None:
    spec = importlib.util.spec_from_file_location("make_lint", LINT / "make.py")
    assert spec and spec.loader
    make = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(make)
    parts = make.standard(make.BOOK.replace("Model", "Orders"), make.sheet_xml())
    with zipfile.ZipFile(BOOK) as z:
        assert {n: z.read(n).decode() for n in z.namelist()} == {n: make.HEAD + t for n, t in parts.items()}


def test_each_mistake_is_found_once_and_nothing_else() -> None:
    result = lint.lint_file(BOOK)
    assert [(f.cell, f.kind) for f in result.mistakes] == [
        ("D3", "inconsistent"), ("D6", "pasted"), ("D9", "short_total"), ("D11", "error")]
    assert result.mistakes[0].detail == "=B3*C2, where the cell above holds =B2*C2"
    assert result.mistakes[1].detail == "20, where the cell above holds =B5*C5"
    assert result.mistakes[2].detail == "=SUM(D2:D7) leaves out D8"
    assert {f.cell for f in result.notes} == {f"E{r}" for r in range(2, 9)}
    assert result.grouped_notes() == [("ORDERS", "E2:E8", 7, "1.22 in =D2*1.22 (and the cells below)")]
    assert not result.ok and result.formulas == 17
    assert result.counts() == {"inconsistent": 1, "pasted": 1, "short_total": 1, "error": 1, "hardcoded": 7}


def formulas_in_column(n: int, form: str = "=B{r}*C{r}", col: str = "D") -> dict[tuple[str, str], str]:
    return {("S", f"{col}{r}"): form.format(r=r) for r in range(1, n + 1)}


def test_edges_of_a_block_are_never_flagged() -> None:
    f = formulas_in_column(5)
    f[("S", "D1")] = "=B1+C1"                     # first cell differs: often a header formula or an opening balance
    f[("S", "D5")] = "=SUM(D1:D4)"                # last cell differs: the total
    assert lint.lint(f, {}).mistakes == []


def test_a_pattern_needs_two_cells_on_one_side() -> None:
    f = formulas_in_column(3)
    f[("S", "D2")] = "=B2*C1"                     # one copy above, one below: not enough to call it a pattern
    assert lint.lint(f, {}).mistakes == []
    f = formulas_in_column(4)
    f[("S", "D2")] = "=B2*C1"
    assert [m.cell for m in lint.lint(f, {}).mistakes] == ["D2"]


def test_copied_across_or_reading_its_own_column_is_left_alone() -> None:
    # a table whose columns are different metrics: E3 differs from D3 and F3 but is copied down its own column
    f = {("S", f"{c}{r}"): f"=A{r}*{k}" for r in range(1, 6) for c, k in (("D", 2), ("F", 2))}
    f |= {("S", f"E{r}"): f"=B{r}/C{r}" for r in range(1, 6)}
    f |= {("S", f"G{r}"): f"=A{r}*2" for r in range(1, 6)}
    assert lint.lint(f, {}).mistakes == []
    # written row by row with absolute references: the same text but for its numbers counts as a copy
    g = {("S", f"{c}{r}"): f"=$X${r}*{c}$1" for r in range(1, 4) for c in "DEFG"}
    g |= {("S", f"E{r}"): f'=IF($X${r}>0,"y","")' for r in range(1, 4)}
    assert lint.lint(g, {}).mistakes == []
    # a growth rate under the totals it compares
    h = {("S", f"G{r}"): f"=SUM(C{r}:F{r})" for r in range(1, 7)}
    h[("S", "G4")] = "=G3/G2-1"
    assert lint.lint(h, {}).mistakes == []


def test_short_totals() -> None:
    f = formulas_in_column(6)
    f[("S", "D8")] = "=SUM(D1:D6)"                # leaves out D7, an empty row: fine
    assert lint.lint(f, {}).mistakes == []
    f[("S", "D7")] = "=B7*C7"                     # now D7 is one of the copies: left out
    assert [(m.cell, m.kind) for m in lint.lint(f, {}).mistakes] == [("D8", "short_total")]
    f[("S", "D8")] = "=SUM(D1:D3)"                # a section subtotal four rows up is a design, not a slip
    assert lint.lint(f, {}).mistakes == []
    row = {("S", f"{c}2"): None for c in "BCDE"}
    values = {("S", f"{c}2"): float(i) for i, c in enumerate("BCDE")}
    total = {("S", "F2"): "=SUM(B2:D2)"}
    assert [(m.cell, m.kind) for m in lint.lint(total, values).mistakes] == [("F2", "short_total")]
    del row


@pytest.mark.parametrize(("formula", "typed"), [
    ("=B3*1.22", ["1.22"]), ("=ROUND(B3,2)", []), ("=B3/100", []), ("=B3*12", []), ("=B3*13", ["13"]),
    ('=IF(A1="1.5",2.5%,0)', ["2.5%"]), ("='Q1 2024'!B3+Data2!C4", []), ("=DATE(2025,10,1)+30", ["30"]),
    ("=ABS(A1-B1)<=1E-9", []), ("=SUM(3:5)+A1:B2", []), ("=LOG10(A1)", []), ("=A1*365.25", ["365.25"]),
])
def test_typed_numbers(formula: str, typed: list[str]) -> None:
    assert lint.numbers(formula) == typed


@pytest.mark.parametrize(("formula", "col", "row", "want"), [
    ("=B3*C3", 4, 3, "=R[0]C[-2]*R[0]C[-1]"),
    ("=$B$3+B$3+$B3", 4, 5, "=R3C2+R3C[-2]+R[-2]C2"),
    ("=SUM(A:A)+SUM(2:$4)", 3, 3, "=SUM(C[-2]:C[-2])+SUM(R[-1]:R4)"),
    ("='My sheet'!A1&\"A1\"", 1, 1, "='MY SHEET'!R[0]C[0]&\"A1\""),
])
def test_relative(formula: str, col: int, row: int, want: str) -> None:
    assert lint.relative(formula, col, row) == want


def test_cli(capsys: pytest.CaptureFixture[str], tmp_path: Path) -> None:
    summary = tmp_path / "summary.md"
    assert main(["lint", str(BOOK), "--summary", str(summary)]) == 1
    out = capsys.readouterr().out
    assert "17 formulas read: 4 likely mistakes; numbers typed in 7 formulas, in 1 place" in out
    assert "Orders!D9  total leaves out cells: =SUM(D2:D7) leaves out D8; probably =SUM(D2:D8)" in out
    assert "E2:E8" not in out
    assert main(["lint", str(BOOK), "--notes"]) == 1
    assert "Orders!E2:E8  number typed in a formula: 1.22 in =D2*1.22" in capsys.readouterr().out
    md = summary.read_text()
    assert md.startswith("### excel-twin lint mistakes.xlsx: 4 likely mistakes") and "| `Orders!D3` |" in md
    assert "| `=B3*C3` |" in md


def test_the_example_breaks_its_pattern(tmp_path: Path) -> None:
    from excel_twin import example
    from excel_twin.coverage import formulas_from_file
    from excel_twin.lint import lint as run
    good, bad = example.build(tmp_path / "good.xlsx"), example.build(tmp_path / "bad.xlsx", broken=True)
    assert run(formulas_from_file(good), {}).mistakes == []
    assert [(m.cell, m.kind) for m in run(formulas_from_file(bad), {}).mistakes] == [("F7", "inconsistent")]


def test_the_sales_plan_holds_three_slips_and_one_typed_rate(tmp_path: Path) -> None:
    from excel_twin import example
    path = example.build_plan(tmp_path / "plan.xlsx")
    found = lint.lint_file(path)
    assert [(m.cell, m.kind) for m in found.mistakes] == example.PLAN_SLIPS
    assert [m.fix for m in found.mistakes] == ["=ROUND(G8*(1+$Q$3),0)", "=ROUND(J11*(1+$Q$3),0)", "=SUM(F3:F16)"]
    assert found.grouped_notes() == [("PLAN", "D14:N14", 11, "1.02 in =ROUND(C14*1.02,0) (and the cells to the right)")]
    assert path.read_bytes() == (LINT / "plan.xlsx").read_bytes()


def test_typed_numbers_group_down_a_column_first_then_along_a_row() -> None:
    formulas = {("S", "B2"): "=A2*1.5", ("S", "B3"): "=A3*1.5", ("S", "C5"): "=B5*0.9", ("S", "D5"): "=C5*0.9",
                ("S", "F5"): "=E5*0.9"}
    groups = lint.lint(formulas, {}).note_groups()
    assert [(g[1], g[2]) for g in groups] == [("B2:B3", 2), ("C5:D5", 2), ("F5", 1)]


def test_vectors_for_the_page_still_match() -> None:
    v = json.loads((LINT / "vectors.json").read_text(encoding="utf-8"))
    for c in v["formulas"]:
        assert lint.relative(c["formula"], c["col"], c["row"]) == c["relative"], c["formula"]
        assert lint.family(c["formula"]) == c["family"]
        assert lint.numbers(c["formula"]) == c["numbers"]
        rows, cols, shifted = c["shift"]
        assert lint.shift(c["formula"], rows, cols) == shifted
    spec = importlib.util.spec_from_file_location("lint_vectors", LINT.parents[1] / "lint_vectors.py")
    assert spec and spec.loader
    lint_vectors = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(lint_vectors)
    assert v["rules"] == json.loads(json.dumps(lint_vectors.rule_cases()))
    assert v["mistakes"] == [[f.sheet, f.cell, f.kind, f.fix] for f in lint.lint_file(BOOK).findings]


def test_each_mistake_comes_with_its_likely_fix() -> None:
    fixes = {f.cell: (f.fix, f.other, f.axis) for f in lint.lint_file(BOOK).mistakes}
    assert fixes == {"D3": ("=B3*C3", "=B2*C2", 0), "D6": ("=B6*C6", "=B5*C5", 0), "D9": ("=SUM(D2:D8)", "", 0),
                     "D11": ("", "", 0)}


@pytest.mark.parametrize(("formula", "rows", "cols", "want"), [
    ("=B2*$C$1+Data!D2:D4&\"A1\"", 3, 1, "=C5*$C$1+Data!E5:E7&\"A1\""),
    ("=SUM(3:$5)+Qualità!B2", 1, 1, "=SUM(4:$5)+Qualità!C3"),
    ("=SUM($A2:A$9)+INDEX($L:$L,2)", 2, 2, "=SUM($A4:C$9)+INDEX($L:$L,2)"),
    ("='Q1 2024'!B3*1.5", 1, 0, "='Q1 2024'!B4*1.5"),
    ("=A1", -1, 0, None),                                   # off the top of the sheet: no fix rather than a #REF!
    ("=XFD1", 0, 1, None),
])
def test_shift(formula: str, rows: int, cols: int, want: str | None) -> None:
    assert lint.shift(formula, rows, cols) == want


def test_a_row_of_copies_gets_the_fix_from_the_left() -> None:
    cols = "BCDEFG"
    formulas = {("S", f"{c}2"): f"={c}1*2" for c in cols}
    formulas[("S", "E2")] = "=D1*2"
    values = {("S", f"{c}1"): 1.0 for c in cols}
    [f] = lint.lint(formulas, values).mistakes
    assert (f.cell, f.kind, f.fix, f.axis) == ("E2", "inconsistent", "=E1*2", 1)


def test_a_row_total_is_run_on_to_the_cell_before_it() -> None:
    values: dict = {("S", f"{c}1"): 1.0 for c in "ABCDE"}
    formulas = {("S", "F1"): "=SUM($A1:C1)"}
    [f] = lint.lint(formulas, values).mistakes
    assert (f.kind, f.fix) == ("short_total", "=SUM($A1:E1)")


def test_a_running_series_may_restart_and_arithmetic_is_not_a_pattern() -> None:
    dates: dict[tuple[str, str], str] = {("S", f"A{r}"): f"=A{r - 1}+1" for r in range(3, 20) if r != 10}
    assert lint.lint(dates, {("S", "A10"): 45000}).mistakes == []               # a new month typed in a run of days
    dates["S", "A10"] = "=A9+3"
    assert lint.lint(dates, {}).mistakes == []                                  # the run skips a weekend
    labels: dict[tuple[str, str], str] = {("S", f"A{r}"): f"=A{r - 1}" for r in range(3, 20) if r != 10}
    assert lint.lint(labels, {("S", "A10"): 7}).mistakes == []
    growth: dict[tuple[str, str], str] = {("S", f"A{r}"): f"=A{r - 1}*1.02" for r in range(3, 20) if r != 10}
    assert [m.kind for m in lint.lint(growth, {("S", "A10"): 7}).mistakes] == ["pasted"]
    days: dict[tuple[str, str], str] = {("S", f"A{r}"): "=-5000*31" for r in range(3, 20)}
    days["S", "A10"] = "=-5000*30"
    assert lint.lint(days, {}).mistakes == []


def test_a_form_that_comes_back_is_a_pattern_of_its_own() -> None:
    f = {("S", f"C{r}"): f"=B{r}*0.9" for r in range(2, 40)}
    for r in (9, 17, 25):
        f["S", f"C{r}"] = f"=B{r}*0.8"
    assert [m.cell for m in lint.lint(f, {}).mistakes] == ["C9", "C17", "C25"]
    f["S", "C33"] = "=B33*0.8"
    assert lint.lint(f, {}).mistakes == []


def test_one_copied_error_is_one_finding_and_inherited_errors_are_only_counted() -> None:
    f = {("S", f"C{r}"): f"=A{r}/B{r}" for r in range(2, 8)} | {("S", "C9"): "=SUM(C2:C7)", ("S", "D1"): "=C9*2"}
    v: dict[tuple[str, str], object] = {("S", c): "#DIV/0!" for c in ("C3", "C5", "C6", "C9", "D1")}
    found = lint.lint(f, v)
    [m] = found.of("error")
    assert (m.cell, m.copies, found.inherited) == ("C3", ("C5", "C6"), 2)
    assert m.detail == "=A3/B3 gives #DIV/0! (and 2 copies)"
    circle = lint.lint({("S", "A1"): "=B1", ("S", "B1"): "=A1"}, {("S", "A1"): "#REF!", ("S", "B1"): "#REF!"})
    assert [m.cell for m in circle.of("error")] == ["A1", "B1"] and circle.inherited == 0


def test_annotations_for_github(tmp_path: Path, capsys) -> None:
    from excel_twin import cli
    assert cli.main(["lint", str(LINT / "plan.xlsx"), "--github"]) == 1
    out = [x for x in capsys.readouterr().out.splitlines() if x.startswith("::error ")]
    assert len(out) == 3 and "title=Plan!H8::differs from" in out[0]
    many = lint.Lint([lint.Finding("S", f"A{r}", "error", "50%\nx") for r in range(1, 20)])
    assert len(many.annotations("a,b.xlsx")) == 10
    assert many.annotations("a,b.xlsx")[0] == "::error file=a%2Cb.xlsx,title=S!A1::formula error: 50%25%0Ax"
