"""The vectors the browser engine is tested against still say what the Python package says (offline: the file is
written by tests/js_vectors.py, which needs LibreOffice and the study's workbooks)."""
import json
import sys
from pathlib import Path

import excel_twin as et
from excel_twin import coverage as cov

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from js_vectors import summary  # noqa: E402

V = json.loads((HERE / "fixtures" / "js_vectors.json").read_text(encoding="utf-8"))


def test_rounding_vectors_match_excel_round():
    assert len(V["round"]) > 1000
    assert all(et.excel_round(x, d) == want for x, d, want in V["round"])


def test_reference_vectors_match_the_reader():
    assert len(V["references"]) > 800
    for c in V["references"]:
        got = [[a.sheet, a.col1, a.row1, a.col2, a.row2] for a in cov.references(c["formula"], c["sheet"])]
        assert got == c["areas"], c["formula"]


def test_the_example_still_gives_the_same_check_and_coverage():
    assert summary(HERE / "fixtures" / "example.xlsx") == V["example"]
