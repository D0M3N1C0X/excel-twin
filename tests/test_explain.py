"""The guide to a workbook in plain words (excel-twin explain): what it says, and that the page says the same."""
from __future__ import annotations

import importlib.util
import json
import re
import sys
from pathlib import Path

import pytest

from excel_twin import explain, workbook
from excel_twin.cli import main
from excel_twin.explain import Rect, rectangles
from excel_twin.words import say, tree, words
from excel_twin.workbook import Workbook

HERE = Path(__file__).parent
GUIDE = HERE / "fixtures" / "guide"
SHOP = GUIDE / "shop.xlsx"
sys.path.insert(0, str(HERE))
import guide_vectors  # noqa: E402

V = json.loads((GUIDE / "vectors.json").read_text(encoding="utf-8"))


def said(formula: str, lang: str = "en") -> str:
    node = tree(formula, lambda m: ["ref", "label", m[0], ""])
    return say(node, lang) if node else ""


def test_the_fixture_is_what_its_maker_writes(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    spec = importlib.util.spec_from_file_location("guide_make", GUIDE / "make.py")
    assert spec and spec.loader
    make = importlib.util.module_from_spec(spec)
    monkeypatch.syspath_prepend(str(HERE / "fixtures" / "odd"))
    monkeypatch.delitem(sys.modules, "make", raising=False)
    spec.loader.exec_module(make)
    monkeypatch.delitem(sys.modules, "make", raising=False)
    monkeypatch.setattr(make, "HERE", tmp_path)
    make.main()
    assert (tmp_path / "shop.xlsx").read_bytes() == SHOP.read_bytes()


def test_the_page_has_the_package_words() -> None:
    assert (HERE.parent / "web" / "words.json").read_bytes() == (
        HERE.parent / "src" / "excel_twin" / "words.json").read_bytes()


def test_both_languages_say_the_same_things() -> None:
    def shape(x: object) -> object:
        if isinstance(x, dict):
            return {k: shape(v) for k, v in x.items()}
        if isinstance(x, list):
            return [shape(v) for v in x]
        return sorted(set(re.findall(r"\{[\d*]\}", str(x))))
    assert shape(words()["en"]) == shape(words()["it"])


def test_the_vectors_the_page_replays_are_current() -> None:
    assert V["wording"] == json.loads(json.dumps(guide_vectors.wording()))
    assert V["guides"] == json.loads(json.dumps(guide_vectors.guides()))


def test_the_facts_of_a_small_workbook() -> None:
    g = explain.explain(workbook.read(SHOP), "shop.xlsx")
    assert (g["formulas"], g["distinct"]) == (19, 7)
    assert [(s["name"], s["role"]) for s in g["sheets"]] == [
        ("Sales", "calc"), ("Settings", "data"), ("Summary", "results")]
    assert [(x["label"], x["cells"], x["used"]) for x in g["inputs"]] == [
        ("Pieces", "C2:C6", 10), ("Big order from", "B2", 5), ("Price list", "B6:B8", 5), ("Day", "A2:A6", 1),
        ("VAT rate", "B1", 1), ("Counted from", "B3", 1)]
    assert [(x["label"], x["cells"]) for x in g["results"]] == [
        ("To pay", "B3"), ("Average order", "B4"), ("Size", "F2:F6")]


def test_the_guide_reads_as_a_person_would_say_it() -> None:
    text = explain.markdown(explain.guide(SHOP))
    assert "| Amount | Sales, E2:E6 | “Pieces” × “Price” | `=C2*D2` |" in text
    assert "“Sales since the first day” × “VAT rate” (sheet Settings), rounded to 2 decimals" in text
    assert "| Counted from | Settings, B3 | 2025-12-10 | 1 formula |" in text
    assert "- 1 typed number is not used by any formula." in text
    italian = explain.markdown(explain.guide(SHOP, "it"))
    assert "| VAT rate | Settings, B1 | 0,22 | 1 formula |" in italian


@pytest.mark.parametrize(("formula", "english", "italian"), [
    ("=SUM(A1:A9)/B1", "(the sum of “A1:A9”) ÷ “B1”", "(la somma di “A1:A9”) ÷ “B1”"),
    ("=IF(A1>0,IF(B1>0,1,2),3)", "(1 if “B1” is more than 0, otherwise 2) if “A1” is more than 0, otherwise 3",
     "(1 se “B1” è più di 0, altrimenti 2) se “A1” è più di 0, altrimenti 3"),
    # a lookup without FALSE takes the nearest value, a frequent surprise: the guide says so
    ("=VLOOKUP(A1,B1:D9,3)", "column 3 of “B1:D9”, in the row of the nearest value not above “A1”",
     "la colonna 3 di “B1:D9”, nella riga del valore più vicino che non supera “A1”"),
    ("=VLOOKUP(A1,B1:D9,3,FALSE)", "column 3 of “B1:D9”, in the row of “A1”",
     "la colonna 3 di “B1:D9”, nella riga di “A1”"),
    ("=VLOOKUP(A1,B1:D9,3,E1)", "VLOOKUP(“A1”; “B1:D9”; 3; “E1”)", "VLOOKUP(“A1”; “B1:D9”; 3; “E1”)"),
    ("=SUM(", "", ""),
])
def test_formulas_in_words(formula: str, english: str, italian: str) -> None:
    assert (said(formula), said(formula, "it")) == (english, italian)


def test_rectangles_cover_every_cell_once() -> None:
    cells = [(c, r) for c in range(1, 4) for r in range(1, 6)] + [(7, 2), (7, 4)]
    got = rectangles(cells)
    assert sorted((c, r) for x in got for c in range(x.col1, x.col2 + 1) for r in range(x.row1, x.row2 + 1)) == sorted(
        cells)
    assert Rect(1, 1, 3, 5) in got
    assert Rect(7, 2, 7, 4) in rectangles(cells, 5)


def test_text_from_the_workbook_cannot_become_markup() -> None:
    book = Workbook()
    book.sheets.append("S<b>")
    book.values.update({("S<B>", "A1"): "<img src=x onerror=alert(1)> | `x`", ("S<B>", "B1"): 2, ("S<B>", "B2"): 4})
    book.formulas[("S<B>", "B2")] = "=B1*2"
    doc = explain.document(explain.explain(book, "<i>.xlsx"))
    page = explain.html(doc)
    assert "<" not in explain.markdown(doc)
    assert "<img" not in page and "<b>" not in page and "<i>" not in page
    rows = [x for x in explain.markdown(doc).splitlines() if "onerror" in x]
    assert rows and all(len(re.findall(r"(?<!\\)\|", x)) == 5 for x in rows)


def test_a_workbook_without_formulas_still_has_a_guide() -> None:
    book = Workbook()
    book.sheets.append("S")
    book.values[("S", "A1")] = 3
    assert explain.markdown(explain.document(explain.explain(book, "x.xlsx"))).startswith("# Guide to x.xlsx")


def test_the_command(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    assert main(["explain", str(SHOP)]) == 0
    assert capsys.readouterr().out == explain.markdown(explain.guide(SHOP))
    out = tmp_path / "guide.html"
    assert main(["explain", str(SHOP), "--html", str(out), "--lang", "it"]) == 0
    assert capsys.readouterr().out == f"wrote {out}\n"
    assert out.read_text(encoding="utf-8").startswith('<!DOCTYPE html>\n<html lang="it">')
