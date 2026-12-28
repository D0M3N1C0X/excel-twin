"""What formulas read through names, tables, runs of sheets, OFFSET and INDIRECT (tests/fixtures/follow): the browser
demo answers the same cases in tests/js/check_engine.mjs."""
from __future__ import annotations

import importlib.util
import zipfile
from pathlib import Path
from types import ModuleType

import pytest

from excel_twin import coverage as cov
from excel_twin import workbook
from excel_twin.follow import Follower
from excel_twin.refs import Area, column_letters, mask, relative, shift

FOLLOW = Path(__file__).parent / "fixtures" / "follow"


def _make() -> ModuleType:
    spec = importlib.util.spec_from_file_location("make_follow", FOLLOW / "make.py")
    assert spec and spec.loader
    make = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(make)
    return make


MAKE = _make()


@pytest.fixture(scope="module")
def book() -> workbook.Workbook:
    return workbook.read(FOLLOW / "follow.xlsx")


def _text(a: Area) -> str:
    first, last = f"{column_letters(a.col1)}{a.row1}", f"{column_letters(a.col2)}{a.row2}"
    return f"{a.sheet}!{first}" + (f":{last}" if last != first else "")


def test_fixture_matches_its_generator() -> None:
    with zipfile.ZipFile(FOLLOW / "follow.xlsx") as z:
        assert {n: z.read(n).decode() for n in z.namelist()} == {n: MAKE.HEAD + t for n, t in MAKE.parts().items()}


@pytest.mark.parametrize(("row", "case"), enumerate(MAKE.cases(), 1))
def test_reads(book: workbook.Workbook, row: int, case: tuple[str, list[str], bool]) -> None:
    formula, cells, complete = case
    key = ("CALC", f"A{row}")
    assert book.formulas[key] == formula
    reads = Follower(book).reads(formula, key)
    assert (sorted({_text(a) for a in reads.areas}), reads.complete) == (sorted(cells), complete)


def test_this_row(book: workbook.Workbook) -> None:
    for text in ("=[@Q1]", "=Sales[@Q1]", "=Sales[[#This Row],[Q1]]"):
        assert [_text(a) for a in Follower(book).reads(text, ("DATA", "C3")).areas] == ["DATA!B3"], text
    assert Follower(book).reads("=[@Q1]", ("CALC", "C3")).areas == []


def test_what_the_file_holds(book: workbook.Workbook) -> None:
    assert book.sheets == ["Jan", "Feb", "Mar", "Data", "Calc", "Reconciliation"]
    assert book.tables["SALES"] == workbook.Table("DATA", 1, 1, 3, 5, 1, 1, ("ITEM", "Q1", "AMOUNT"))
    assert book.spills == {("DATA", "H2"): "H4"}
    assert book.formulas[("DATA", "C4")] == "=B4*2" and book.shared[("DATA", "C4")] == ("DATA", "C2")
    assert book.names["DOUBLED"] == "Rate*Data!$F$2"


def test_coverage_through_a_table_and_a_spilled_array() -> None:
    c = cov.coverage_of_file(FOLLOW / "follow.xlsx")
    assert {k for k in c.covered if k[0] == "DATA"} == {("DATA", x) for x in ("C2", "C3", "C4", "H2")}
    assert c.unfollowed == []


def test_references_that_only_look_like_cells() -> None:
    assert mask('=A1&"B2"+Sales[Q1]') == '=A1&"  "+Sales[  ]'
    assert relative("=Sales[Q1]*B2", 3, 2) == "=Sales[Q1]*R[0]C[-1]"
    assert shift("=Sales[Q1]*B2+'Q1 24'!A1", 1, 1) == "=Sales[Q1]*C3+'Q1 24'!B2"
    assert shift("=A1", -1, 0) is None and shift("=XFD1", 0, 1) is None


def test_a_document_type_is_refused(tmp_path: Path) -> None:
    # the way a tiny file grows without end when its entities are expanded
    path = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(path, "w") as z:
        for name, text in MAKE.parts().items():
            z.writestr(name, ('<!DOCTYPE x [<!ENTITY a "aa">]>' if name == "xl/workbook.xml" else "") + text)
    with pytest.raises(workbook.UnreadableWorkbook, match="document type"):
        workbook.read(path)
