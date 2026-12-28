"""Shapes of real workbooks that once broke a reader, rebuilt by tests/fixtures/odd/make.py. The browser demo reads
the same files in tests/js/check_engine.mjs, so the two readers are held to the same answers."""
from __future__ import annotations

import datetime
import importlib.util
import zipfile
from pathlib import Path

import pytest

from excel_twin import UnreadableWorkbook
from excel_twin.cli import main
from excel_twin.coverage import formulas_from_file
from excel_twin.diff import diff
from excel_twin.evaluate import values_from_saved

ODD = Path(__file__).parent / "fixtures" / "odd"


def test_fixtures_match_their_generator() -> None:
    spec = importlib.util.spec_from_file_location("make_odd", ODD / "make.py")
    assert spec and spec.loader
    make = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(make)
    for name, parts in make.WRITERS.items():
        with zipfile.ZipFile(ODD / name) as z:
            assert {n: z.read(n).decode() for n in z.namelist()} == {n: make.HEAD + t for n, t in parts.items()}, name


@pytest.mark.parametrize("name", ["text_equals.xlsx", "strict.xlsx", "backslash.xlsx", "zip64.xlsx"])
def test_text_that_starts_with_equals_is_not_a_formula(name: str) -> None:
    # and a sheet that declares the whole grid as its dimension is read in a moment, not row by empty row; the same
    # sheet in Strict Open XML, with backslashes in the part names, or in a ZIP64 archive reads the same
    path = ODD / name
    assert formulas_from_file(path) == {("MODEL", "B1"): "=1+1", ("MODEL", "B2"): "=B1*3"}
    assert values_from_saved(path) == {("MODEL", "A1"): "=", ("MODEL", "B1"): 2, ("MODEL", "A2"): "=SUM(1)",
                                       ("MODEL", "B2"): 6}
    assert diff(path, path).ok


def test_prefixed_package_reads_like_a_plain_one() -> None:
    path = ODD / "prefixed.xlsx"
    assert formulas_from_file(path) == {("MODEL", "B1"): "=3*4"}
    assert values_from_saved(path) == {("MODEL", "A1"): "a\nb & <c>", ("MODEL", "B1"): 12,
                                       ("MODEL", "A2"): datetime.date(2026, 12, 23), ("MODEL", "B2"): "Tokyo"}


def test_unreadable_files_say_why(capsys: pytest.CaptureFixture[str]) -> None:
    name, reason = "encrypted.xlsx", "password-protected or in the old .xls format"
    with pytest.raises(UnreadableWorkbook, match=reason):
        formulas_from_file(ODD / name)
    assert main(["coverage", str(ODD / name)]) == 2
    err = capsys.readouterr().err
    assert err.startswith(f"excel-twin: {name}") and reason in err and "Traceback" not in err


def test_not_a_zip(tmp_path: Path) -> None:
    path = tmp_path / "notes.xlsx"
    path.write_text("a,b\n1,2\n")
    with pytest.raises(UnreadableWorkbook, match="not an .xlsx file"):
        values_from_saved(path)
