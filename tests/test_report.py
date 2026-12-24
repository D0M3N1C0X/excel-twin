"""The report to send (excel-twin lint --html) and the workbook as text for git diff (excel-twin text)."""
from __future__ import annotations

import json
import re
import shutil
import subprocess
from pathlib import Path

import pytest

from excel_twin import __version__, lint, report, text
from excel_twin.cli import main

HERE = Path(__file__).parent
BOOK = HERE / "fixtures" / "lint" / "mistakes.xlsx"
ROOT = HERE.parent


def page_data(page: str) -> dict:
    m = re.search(r'<script id="report-data" type="application/json">(.*?)</script>', page, re.S)
    assert m
    return json.loads(m.group(1))


def test_the_page_in_the_demo_is_the_package_template() -> None:
    assert (ROOT / "web" / "report.html").read_bytes() == (ROOT / "src" / "excel_twin" / "report.html").read_bytes()
    assert report.template().count(report.PLACEHOLDER) == 1


def test_the_demo_writes_the_same_version() -> None:
    engine = (ROOT / "web" / "engine.js").read_text(encoding="utf-8")
    assert f'export const VERSION = "{__version__}";' in engine


def test_report_content() -> None:
    found, page = report.build(BOOK)
    d = page_data(page)
    assert (d["file"], d["lang"], d["version"], d["formulas"], d["mistakes"], d["notes"]) == (
        "mistakes.xlsx", "en", __version__, 17, 4, 7)
    assert [(x["cell"], x["kind"], x["here"], x["other"], x["left"], x["value"], x["fix"]) for x in d["findings"]] == [
        ("D3", "inconsistent", "=B3*C2", "=B2*C2", "", "", "=B3*C3"),
        ("D6", "pasted", "20", "=B5*C5", "", "", "=B6*C6"),
        ("D9", "short_total", "=SUM(D2:D7)", "", "D8", "", "=SUM(D2:D8)"),
        ("D11", "error", "=1/(B11)", "", "", "#DIV/0!", ""),
    ]
    [sheet] = d["sheets"]
    assert (sheet["name"], sheet["rows"], sheet["cols"], sheet["mistakes"], sheet["notes"]) == ("Orders", 11, 5, 4, 7)
    cells = {(r, c + i): k for r, c, n, k in sheet["runs"] for i in range(n)}
    kinds = report.CELL_KINDS
    assert [kinds[cells[(r, 4)]] for r in (2, 3, 6, 9, 11)] == ["formula", "mistake", "mistake", "mistake", "mistake"]
    assert (kinds[cells[(2, 5)]], kinds[cells[(2, 2)]], kinds[cells[(1, 1)]]) == ("note", "number", "text")
    assert d["groups"] == [{"sheet": "Orders", "cells": "E2:E8", "n": 7, "typed": "1.22", "formula": "=D2*1.22"}]
    assert found.formulas == 17


def test_the_page_vectors_still_match() -> None:
    v = json.loads((HERE / "fixtures" / "lint" / "vectors.json").read_text(encoding="utf-8"))
    formulas, values, names = lint.read(BOOK)
    assert v["report"] == report.data(lint.lint(formulas, values, names), formulas, values, BOOK.name, "it")
    plan = BOOK.with_name("plan.xlsx")
    formulas, values, names = lint.read(plan)
    assert v["plan"] == report.data(lint.lint(formulas, values, names), formulas, values, plan.name, "en")


def test_data_cannot_close_its_script_element() -> None:
    text_ = report.dumps({"file": "</script><script>alert(1)</script>\u2028"})
    assert "<" not in text_ and "\u2028" not in text_
    assert json.loads(text_)["file"].startswith("</script>")


def test_cli_writes_one_report_or_a_folder(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    out = tmp_path / "r.html"
    assert main(["lint", str(BOOK), "--html", str(out), "--lang", "it"]) == 1
    assert page_data(out.read_text(encoding="utf-8"))["lang"] == "it"
    assert f"report -> {out}" in capsys.readouterr().out
    other = tmp_path / "copy.xlsx"
    shutil.copy(BOOK, other)
    assert main(["lint", str(BOOK), str(other), "--html", str(tmp_path / "reports")]) == 1
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == ["copy.html", "mistakes.html"]


def test_text_has_one_line_per_cell() -> None:
    lines = list(text.lines(BOOK))
    assert lines[0] == "Orders!A1  Item"
    assert "Orders!D3  =B3*C2  → 50" in lines and "Orders!D6  20" in lines
    assert "Orders!D11  =1/(B11)  → #DIV/0!" in lines
    assert len(lines) == len(set(lines))


@pytest.mark.parametrize(("value", "want"), [
    (20.0, "20"), (0.1, "0.1"), (True, "TRUE"), ("two\nlines", "two\\nlines"), (1e20, "1e+20"),
])
def test_text_values(value: object, want: str) -> None:
    import datetime
    assert text.value(value) == want
    assert text.value(datetime.datetime(2026, 1, 31)) == "2026-01-31"


def test_cli_text(capsys: pytest.CaptureFixture[str]) -> None:
    assert main(["text", str(BOOK)]) == 0
    assert capsys.readouterr().out.startswith("Orders!A1  Item\n")


@pytest.mark.skipif(shutil.which("git") is None, reason="needs git")
def test_setup_makes_git_diff_read_workbooks(tmp_path: Path) -> None:
    subprocess.run(["git", "init", "-q"], cwd=tmp_path, check=True)
    (tmp_path / ".gitattributes").write_text("*.csv text", encoding="utf-8")
    done = text.setup(tmp_path)
    assert len(done) == 2
    assert (tmp_path / ".gitattributes").read_text(encoding="utf-8") == (
        "*.csv text\n*.xlsx diff=excel-twin\n*.xlsm diff=excel-twin\n")
    got = subprocess.run(["git", "config", "diff.excel-twin.textconv"], cwd=tmp_path, capture_output=True, text=True)
    assert got.stdout.strip() == "excel-twin text"
    assert len(text.setup(tmp_path)) == 1                       # a second run changes nothing in .gitattributes


@pytest.mark.skipif(shutil.which("git") is None or shutil.which("excel-twin") is None, reason="needs git and the CLI")
def test_git_diff_shows_the_cells_that_changed(tmp_path: Path) -> None:
    def git(*args: str) -> str:
        return subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.com",
                               "-c", f"diff.{text.DRIVER}.textconv=excel-twin text", *args],
                              cwd=tmp_path, capture_output=True, text=True, check=True).stdout
    git("init", "-q")
    (tmp_path / ".gitattributes").write_text("*.xlsx diff=excel-twin\n", encoding="utf-8")
    shutil.copy(HERE / "fixtures" / "example.xlsx", tmp_path / "book.xlsx")
    git("add", ".")
    git("commit", "-qm", "first")
    shutil.copy(HERE / "fixtures" / "example_v2.xlsx", tmp_path / "book.xlsx")
    out = git("diff")
    assert "Binary files" not in out
    assert re.search(r"^[-+]\S+![A-Z]+\d+  ", out, re.M)
