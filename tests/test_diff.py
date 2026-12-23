import shutil
import subprocess
from pathlib import Path

import pytest

import excel_twin as et
from excel_twin import cli, mutate
from excel_twin.diff import Cell, compare

BOOK = Path(__file__).parent / "fixtures" / "example.xlsx"  # saved by LibreOffice: formulas carry their results


def planted(tmp_path: Path, cell: str, new: object) -> Path:
    out = tmp_path / f"{cell}.xlsx"
    mutate.plant(BOOK, out, "Model", cell, new)
    return out


def test_a_file_compared_with_itself_has_no_change():
    d = et.diff.diff(BOOK, BOOK)
    assert d.changes == [] and d.ok


def test_a_value_pasted_over_its_formula_is_named_as_such(tmp_path):
    d = et.diff.diff(BOOK, planted(tmp_path, "B3", 34.25))  # B3 = ROUND(B1*B2,2) showed 34.25
    assert [(c.kind, c.cell) for c in d.changes] == [("pasted", "B3")]
    assert not d.ok and d.lost[0].before == "=ROUND(B1*B2,2)"


def test_a_typed_value_over_a_formula_is_overwritten_and_fails(tmp_path):
    d = et.diff.diff(BOOK, planted(tmp_path, "B3", 99))
    assert [c.kind for c in d.changes] == ["overwritten"] and not d.ok


def test_an_edited_formula_or_a_changed_input_is_reported_but_passes(tmp_path):
    assert [c.kind for c in et.diff.diff(BOOK, planted(tmp_path, "B3", "=ROUND(B1*B2,1)")).changes] == ["changed"]
    d = et.diff.diff(BOOK, planted(tmp_path, "B1", 4))
    assert [c.kind for c in d.changes] == ["inputs"] and d.ok


def test_kinds_from_cells():
    f = Cell(formula="=A1*2", shown=4)
    old = {("S", "A2"): f, ("S", "A3"): f, ("S", "A4"): f, ("S", "A5"): Cell(value=1), ("S", "A6"): f}
    new = {("S", "A2"): Cell(value=4.0), ("S", "A3"): Cell(value=5), ("S", "A5"): Cell(formula="=1"),
           ("S", "A6"): Cell(formula="=A1*2", shown=9), ("T", "A1"): Cell(value=1)}
    d = compare(old, new)
    assert [(c.kind, c.cell) for c in d.changes] == [("pasted", "A2"), ("overwritten", "A3"), ("cleared", "A4"),
                                                     ("added", "A5")]
    assert d.sheets_added == ["T"] and d.counts()["cleared"] == 1


def test_a_deleted_sheet_loses_its_formulas_and_a_renamed_one_does_not():
    f = Cell(formula="=S!A1*2", shown=4)
    old = {("S", "A1"): Cell(value=2), ("Costs", "A1"): Cell(value="Total"), ("Costs", "B1"): f}
    d = compare(old, {("S", "A1"): Cell(value=2)})
    assert [(c.kind, c.sheet, c.cell) for c in d.changes] == [("cleared", "Costs", "B1")]
    assert not d.ok and d.sheets_removed == ["Costs"]
    renamed = compare(old, {("S", "A1"): Cell(value=2), ("Costs 2027", "A1"): Cell(value="Total"),
                            ("Costs 2027", "B1"): f})
    assert renamed.ok and renamed.sheets_added == ["Costs 2027"] and renamed.sheets_removed == ["Costs"]
    assert compare({**old, ("Notes", "A1"): Cell(value="x")}, old).ok      # a sheet without formulas


def test_a_missing_file_or_an_unknown_revision_is_an_error_not_a_pass(tmp_path, capsys):
    missing = str(tmp_path / "missing.xlsx")
    for argv in (["diff", str(BOOK), missing], ["diff", missing, str(BOOK)], ["diff", missing, "--git"],
                 ["check", missing], ["coverage", missing]):
        assert cli.main(argv) == 2, argv
        assert "missing.xlsx does not exist" in capsys.readouterr().err
    outside = tmp_path / "outside.xlsx"
    shutil.copy(BOOK, outside)
    assert cli.main(["diff", str(outside), "--git"]) == 2


def test_a_formula_never_calculated_cannot_be_called_pasted():
    d = compare({("S", "A1"): Cell(formula="=1+1")}, {("S", "A1"): Cell(value=2)})
    assert d.changes[0].kind == "overwritten"


def test_cli_fails_on_a_lost_formula_and_writes_markdown(tmp_path, capsys):
    summary = tmp_path / "summary.md"
    assert cli.main(["diff", str(BOOK), str(planted(tmp_path, "B3", 34.25)), "--summary", str(summary)]) == 1
    assert "pasted as values" in capsys.readouterr().out
    assert "❌" in summary.read_text() and "Model!B3" in summary.read_text()
    assert cli.main(["diff", str(BOOK), str(BOOK)]) == 0


@pytest.mark.skipif(not shutil.which("git"), reason="git not installed")
def test_cli_compares_with_the_last_commit(tmp_path):
    def git(*args: str) -> None:
        subprocess.run(["git", "-c", "user.email=t@t", "-c", "user.name=t", *args], cwd=tmp_path, check=True,
                       capture_output=True)
    git("init", "-q")
    book = tmp_path / "model.xlsx"
    shutil.copy(BOOK, book)
    git("add", "model.xlsx")
    git("commit", "-qm", "model")
    assert cli.main(["diff", str(book), "--git"]) == 0
    mutate.plant(BOOK, book, "Model", "B3", 34.25)
    assert cli.main(["diff", str(book), "--git"]) == 1
    fresh = tmp_path / "fresh.xlsx"
    shutil.copy(BOOK, fresh)
    assert cli.main(["diff", "--git", "HEAD", str(fresh)]) == 0      # not committed yet: skipped, not failed
    assert cli.main(["diff", str(book), "--git", "no-such-branch"]) == 2      # a typo must not pass


def test_the_two_version_fixture_the_browser_reads():
    """tests/js/check_engine.mjs expects the same changes from web/engine.js on the same two files."""
    d = et.diff.diff(BOOK, BOOK.with_name("example_v2.xlsx"))
    assert [(c.kind, c.sheet, c.cell, c.before, c.after) for c in d.changes] == [
        ("inputs", "Model", "B1", "22.83", "4"),
        ("pasted", "Model", "B3", "=ROUND(B1*B2,2)", "34.25"),
        ("changed", "Model", "B4", '=IF(B3>30,"high","low")', '=IF(B3>40,"high","low")'),
        ("overwritten", "Model", "B5", "=B3/B2", "1")]
