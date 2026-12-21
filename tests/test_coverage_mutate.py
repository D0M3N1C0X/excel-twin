import random
import zipfile

import pytest

import excel_twin as et
from excel_twin import cli, mutate
from excel_twin import coverage as cov


def test_references_read_cells_ranges_columns_and_other_sheets():
    refs = cov.references("=SUM(B2:B40)+'P&L''s'!$C$5*Data!A:A-LOG10(C3)+1E-9+\"D4\"", "Model")
    assert refs == [cov.Area("MODEL", 2, 2, 2, 40), cov.Area("P&L'S", 3, 5, 3, 5),
                    cov.Area("DATA", 1, 1, 1, cov.MAX_ROW), cov.Area("MODEL", 3, 3, 3, 3)]


def test_function_names_exponents_and_strings_are_not_references():
    assert cov.references('=LOG10(2)*ATAN2(1,1)+1E-9+"A1"&TRUE', "S") == []


def test_columns_round_trip():
    for n in (1, 26, 27, 52, 702, 703, 16384):
        assert cov.column_number(cov.column_letters(n)) == n


def test_coverage_follows_references_through_formulas(make):
    path, _ = make()
    c = cov.coverage(cov.formulas_from_file(path))
    # Model!B3, B4 and B5 are checked; B4 and B5 depend on B3: all three are reached
    assert c.formulas == 3 and c.covered == {("MODEL", "B3"), ("MODEL", "B4"), ("MODEL", "B5")}
    assert c.share == 1.0 and c.by_sheet == {"MODEL": (3, 3)}


def test_a_formula_no_row_reaches_is_uncovered(make, tmp_path):
    from openpyxl import load_workbook
    path, _ = make()
    wb = load_workbook(path)
    wb["Model"]["B6"] = "=B3*2"                       # shown to a reader, never reconciled
    wb.create_sheet("Summary")["A1"] = "=Model!B3+Model!B6"
    wb.save(path)
    c = cov.coverage(cov.formulas_from_file(path))
    assert c.formulas == 5 and len(c.covered) == 3
    assert c.by_sheet["SUMMARY"] == (0, 1)
    assert cov.Coverage(0).share == 0.0


def test_cli_reports_coverage(make, capsys):
    path, _ = make()
    assert cli.main(["coverage", str(path)]) == 0
    out = capsys.readouterr().out
    assert "3 of 3 (100.0%)" in out and "MODEL: 3 of 3" in out


@pytest.mark.parametrize(("kind", "formula", "expected"), [
    ("range_short", "=SUM(Data!B2:B40)", "=SUM(Data!B2:B39)"),
    ("ref_shift", "=$C$5*2", "=$C$6*2"),
    ("operator_swap", "=A1-B1", "=A1+B1"),
    ("constant_nudge", "=A1*0.25", "=A1*0.275"),
    ("comparison_flip", '=IF(A1>=10,"x","y")', '=IF(A1>10,"x","y")'),
    ("round_dropped", "=ROUND(A1*B1,2)+1", "=(A1*B1)+1"),
])
def test_each_kind_of_error(kind, formula, expected):
    assert mutate.OPERATORS[kind](formula, random.Random(0)) == expected


@pytest.mark.parametrize("kind", list(mutate.OPERATORS))
def test_a_formula_with_nothing_to_change_is_left_alone(kind):
    assert mutate.OPERATORS[kind]('="text"&TRUE', random.Random(0)) is None


def test_strings_and_exponents_are_never_touched():
    rng = random.Random(0)
    assert mutate.operator_swap('="a-b"&1E-9', rng) is None
    assert mutate.range_short("=SUM(B2:B2)", rng) is None       # one row: nothing to shorten


def test_plant_changes_one_cell_and_nothing_else(make, tmp_path):
    path, _ = make()
    target = tmp_path / "planted.xlsx"
    mutate.plant(path, target, "Model", "B5", "=B3*B2")
    assert mutate.formula_at(target, "Model", "B5") == "=B3*B2"
    assert mutate.formula_at(path, "Model", "B5") == "=B3/B2"
    with zipfile.ZipFile(path) as a, zipfile.ZipFile(target) as b:
        assert a.namelist() == b.namelist()
        changed = [n for n in a.namelist() if a.read(n) != b.read(n)]
    assert len(changed) == 1 and changed[0].startswith("xl/worksheets/")
    report = et.check(et.values_from_formulas(target))
    assert not report.ok and report.mismatches[0][1] == "Ratio"


@pytest.mark.parametrize(("value", "seen"), [(34.25, 34.25), ("high", "high"), (True, True), (None, None)])
def test_a_pasted_value_replaces_the_formula(make, tmp_path, value, seen):
    path, _ = make()
    target = tmp_path / "pasted.xlsx"
    mutate.plant(path, target, "Model", "B3", value)
    assert mutate.formula_at(target, "Model", "B3") is None
    from openpyxl import load_workbook
    assert load_workbook(target)["Model"]["B3"].value == seen


def test_plant_refuses_a_cell_that_is_not_there(make, tmp_path):
    path, _ = make()
    with pytest.raises(KeyError):
        mutate.plant(path, tmp_path / "x.xlsx", "Model", "Z99", 1)


def test_a_pasted_date_stays_a_date(make, tmp_path):
    import datetime

    from openpyxl.utils.datetime import to_excel
    path, _ = make()
    for when in (datetime.datetime(2027, 6, 7), datetime.date(2027, 6, 7), datetime.time(18, 30)):
        target = tmp_path / "date.xlsx"
        mutate.plant(path, target, "Model", "B3", when)
        assert mutate._serial(when) == to_excel(when)
        assert et.values_from_formulas(target)[("MODEL", "B3")] == pytest.approx(to_excel(when), rel=1e-14)
