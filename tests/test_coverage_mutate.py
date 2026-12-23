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


def test_reconciliation_written_from_python_checks_both_ways(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "P&L"
    ws["A1"], ws["B1"], ws["B2"], ws["B3"] = "Revenue", 120.5, "=B1*2", '="ok"'
    rec = et.Reconciliation().add("'P&L'!B2", 241.0, item="Twice").add("'P&L'!B3", "ok").add("'P&L'!B1", 999)
    assert rec.write(wb) == 3
    assert rec.write(wb) == 3                     # writing again replaces the sheet
    assert wb.sheetnames == ["P&L", "Reconciliation"]
    path = tmp_path / "w.xlsx"
    wb.save(path)
    report = et.check(et.values_from_formulas(path))
    assert report.checks == 3 and [m[1] for m in report.mismatches] == ["'P&L'!B1"]
    assert report.summary == "1 of 3 checks do not match"
    assert "| P&L | 'P&L'!B1 | 999 | 120.5 |" in report.markdown("w.xlsx")
    assert cov.coverage(cov.formulas_from_file(path)).share == 1.0


def test_the_summary_cell_does_not_claim_a_match_when_a_row_is_an_error(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"], ws["A2"] = "=1/0", 3
    rec = et.Reconciliation()
    rec.add("Model!A1", 5).add("Model!A2", 3)
    rec.write(wb)
    wb.save(tmp_path / "error.xlsx")
    report = et.check(et.values_from_formulas(tmp_path / "error.xlsx"))
    assert not report.ok and report.summary == "1 of 2 checks do not match"


def test_accented_sheets_and_whole_rows_are_references():
    got = [(a.sheet, a.col1, a.row1, a.col2, a.row2) for a in cov.references("=Qualità!B3+SUM(3:$5)", "S")]
    assert got == [("QUALITÀ", 2, 3, 2, 3), ("S", 1, 3, 16384, 5)]


def test_reconciliation_refuses_what_a_cell_cannot_hold():
    with pytest.raises(ValueError):
        et.Reconciliation().add("B2", 1)
    with pytest.raises(TypeError):
        et.Reconciliation().add("S!B2", [1])
    with pytest.raises(ValueError):
        et.Reconciliation().write(None)


def test_example_passes_and_its_broken_twin_fails(tmp_path, capsys):
    good, bad, md = tmp_path / "good.xlsx", tmp_path / "bad.xlsx", tmp_path / "summary.md"
    assert cli.main(["example", str(good)]) == 0 and cli.main(["example", str(bad), "--break"]) == 0
    assert cli.main(["check", str(good), "--formulas"]) == 0
    assert cli.main(["check", str(bad), "--formulas", "--summary", str(md)]) == 1
    assert "2 of 9 checks do not match" in md.read_text() and "Chiara: charges" in md.read_text()
    assert cli.main(["coverage", str(good), "--min", "0.99"]) == 0
    capsys.readouterr()


def test_coverage_minimum_fails_below(make, tmp_path, capsys):
    from openpyxl import load_workbook
    path, _ = make()
    wb = load_workbook(path)
    wb["Model"]["B9"] = "=B3*3"
    wb.save(path)
    assert cli.main(["coverage", str(path), "--min", "0.9"]) == 1
    assert "below the minimum" in capsys.readouterr().out


def test_a_passing_report_in_markdown(make):
    path, _ = make()
    assert et.check(et.values_from_formulas(path)).markdown("book.xlsx").startswith("### ✅ book.xlsx: all 3 checks")


def _named_book(path):
    from openpyxl import Workbook
    from openpyxl.workbook.defined_name import DefinedName
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["B2"] = "=10*3"
    ws["B4"] = "=4+4"
    ws["B3"] = "=Base*2+Local"
    wb.defined_names["Base"] = DefinedName("Base", attr_text="Model!$B$2")
    wb.defined_names["Print"] = DefinedName("Print", attr_text="0.25")           # a constant: not a reference
    ws.defined_names["Local"] = DefinedName("Local", attr_text="Model!$B$4")    # local to Model
    et.Reconciliation().add("Model!B3", 68).write(wb)
    wb.save(path)
    return path


def test_defined_names_are_followed(tmp_path):
    book = _named_book(tmp_path / "named.xlsx")
    names = cov.names_from_file(book)
    assert set(names) == {"BASE", "MODEL!LOCAL"}
    formulas = cov.formulas_from_file(book)
    assert cov.coverage(formulas).share == pytest.approx(1 / 3)
    assert cov.coverage(formulas, names=names).share == 1
    assert cli.main(["coverage", str(book), "--min", "1"]) == 0


def test_the_names_fixture_the_browser_reads_is_what_python_builds(tmp_path):
    from pathlib import Path
    fixture = Path(__file__).parent / "fixtures" / "named.xlsx"
    built = _named_book(tmp_path / "named.xlsx")
    assert cov.formulas_from_file(fixture) == cov.formulas_from_file(built)
    assert cov.names_from_file(fixture) == cov.names_from_file(built)


def test_a_name_is_not_a_function_a_sheet_or_a_string():
    names = {"RATE": [cov.Area("S", 2, 1, 2, 1)]}
    assert cov.references('=RATE(1,2,3)+Rate!A1+"Rate"', "S", names) == [cov.Area("RATE", 1, 1, 1, 1)]
    assert len(cov.references("=rate*2", "S", names)) == 1


def test_a_dataframe_is_reconciled_where_to_excel_wrote_it(tmp_path):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame({"Headcount": [12, 30], "Cost": [1.5e5, float("nan")]}, index=["Sales", "Ops"])
    path = tmp_path / "frame.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        frame.to_excel(writer, sheet_name="Summary", startrow=2, startcol=1)
        rec = et.Reconciliation().add_frame(frame, "Summary!B3")
        rec.write(writer.book)
    assert [(r.ref, r.value, r.item) for r in rec.rows] == [
        ("Summary!C4", 12, "Sales · Headcount"), ("Summary!D4", 150000.0, "Sales · Cost"),
        ("Summary!C5", 30, "Ops · Headcount")]                        # NaN leaves the cell empty: skipped
    assert type(rec.rows[0].value) is int                              # NumPy scalars become Python values
    report = et.check(et.values_from_formulas(path))
    assert report.ok and report.checks == 3


def test_add_frame_refusals():
    pd = pytest.importorskip("pandas")
    with pytest.raises(ValueError):
        et.Reconciliation().add_frame(pd.DataFrame({"a": [1]}), "B3")
    with pytest.raises(TypeError):
        et.Reconciliation().add_frame([1, 2], "S!A1")
    wide = pd.DataFrame([[1]], columns=pd.MultiIndex.from_tuples([("a", "b")]))
    with pytest.raises(ValueError):
        et.Reconciliation().add_frame(wide, "S!A1")
