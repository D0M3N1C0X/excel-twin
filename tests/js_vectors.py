"""
Writes tests/fixtures/js_vectors.json and tests/fixtures/example.xlsx, which tests/js/check_engine.mjs replays with
web/engine.js and web/book.js: Excel's rounding, reference reading, the check and the coverage must give what the
Python package gives. tests/test_js_vectors.py checks offline that the file still agrees with the package.

    python tests/js_vectors.py        # needs LibreOffice, and the study's workbooks in study/.cache/source
"""
import json
import random
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula

import excel_twin as et
from excel_twin import coverage as cov
from excel_twin.recalc import recalc_many

HERE = Path(__file__).resolve().parent
FIXTURES = HERE / "fixtures"
sys.path.insert(0, str(HERE))
from conftest import build  # noqa: E402

SEED = 7


def rounding_cases() -> list[list[float]]:
    rng = random.Random(SEED)
    cases = []
    for cents in range(0, 100000, 211):                     # every kind of half-cent tie
        cases.append([cents / 100 + 0.005, 2])
        cases.append([-(cents / 100 + 0.005), 2])
    for _ in range(400):
        d = rng.randint(-3, 6)
        cases.append([round(rng.uniform(-1e7, 1e7), rng.randint(0, 9)), d])
    cases += [[34.245, 2], [2.675, 2], [1.005, 2], [0.0, 2], [1e20, 10], [123456789.125, 2], [0.000123445, 7]]
    return [[x, d, et.excel_round(x, d)] for x, d in cases]


def reference_cases(per_book: int = 80) -> list[dict]:
    rng = random.Random(SEED)
    out = []
    for path in sorted((HERE.parent / "study" / ".cache" / "source").glob("*.xlsx")):
        f = cov.formulas_from_file(path)
        keys = sorted(f)
        for sheet, ref in rng.sample(keys, min(per_book, len(keys))):
            out.append({"sheet": sheet, "formula": f[(sheet, ref)]})
    out += [{"sheet": "MODEL", "formula": "=SUM(B2:B40)+'P&L''s'!$C$5*Data!A:A-LOG10(C3)+1E-9+\"D4\""},
            {"sheet": "S", "formula": '=LOG10(2)*ATAN2(1,1)+1E-9+"A1"&TRUE'},
            {"sheet": "S", "formula": "=Qualità!B3+SUM(3:$5)+SUM(Übersicht!7:7)+HOUR(0.5)*24"}]
    for c in out:
        c["areas"] = [[a.sheet, a.col1, a.row1, a.col2, a.row2] for a in cov.references(c["formula"], c["sheet"])]
    return out


def example(tmp: Path) -> Path:
    """The test model, plus a summary sheet no row reaches, an array formula and one row that does not match."""
    raw = tmp / "example.xlsx"
    build(raw, python_values={"Ratio": 22.84})
    wb = load_workbook(raw)
    s = wb.create_sheet("Summary", 1)
    s["A1"], s["B1"] = "Revenue shown", "=Model!B3"
    s["A2"], s["B2"] = "Twice", "=B1*2"
    s["A3"] = "Largest"
    s["B3"] = ArrayFormula("B3", "=MAX(IF(Model!B1:B2>1,Model!B1:B2))")
    s["A4"], s["B4"] = "Flag", True
    wb.save(raw)
    et.normalise(raw)
    return recalc_many([raw], tmp / "calc")[0]


def summary(path: Path) -> dict:
    values = et.values_from_saved(path)
    r = et.check(values)
    c = cov.coverage(cov.formulas_from_file(path))
    return {"checks": r.checks, "mismatches": [list(m) for m in r.mismatches], "formula_errors": len(r.formula_errors),
            "summary": r.summary, "ok": r.ok, "formulas": c.formulas,
            "covered": sorted(f"{s}\t{ref}" for s, ref in c.covered),
            "by_sheet": [[s, a, b] for s, (a, b) in c.by_sheet.items()]}


def main() -> int:
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:
        calc = example(Path(tmp))
        target = FIXTURES / "example.xlsx"
        target.write_bytes(calc.read_bytes())
    data = {"_note": "Written by tests/js_vectors.py from the Python package; replayed by tests/js/check_engine.mjs.",
            "round": rounding_cases(), "references": reference_cases(), "example": summary(FIXTURES / "example.xlsx")}
    text = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    (FIXTURES / "js_vectors.json").write_text(text + "\n", encoding="utf-8")
    e = data["example"]
    print(f"{len(data['round'])} rounding cases, {len(data['references'])} formulas, "
          f"example: {e['checks']} checks, {e['formulas']} formulas")
    return 0


if __name__ == "__main__":
    sys.exit(main())
