"""
Writes tests/fixtures/lint/vectors.json, which tests/js/check_engine.mjs replays with web/engine.js: the relative form,
the family, the typed numbers and a shifted copy of the 880 portfolio formulas in js_vectors.json (each read as if it
sat in a cell picked by a fixed seed), and every finding of tests/fixtures/lint/mistakes.xlsx with the content of its
report, and the report of tests/fixtures/lint/plan.xlsx (``excel-twin example --plan``). tests/test_lint.py and
tests/test_report.py check offline that the file still agrees with the package.

    python tests/lint_vectors.py
"""
import json
import random
from pathlib import Path

from excel_twin import lint, report

HERE = Path(__file__).resolve().parent
FIXTURES = HERE / "fixtures"
SEED = 11


def formula_cases() -> list[dict]:
    rng = random.Random(SEED)
    refs = json.loads((FIXTURES / "js_vectors.json").read_text(encoding="utf-8"))["references"]
    extra = ["=SUM(B2:B9)*1.22+ROUND(C3,2)-DATE(2025,10,1)", "=IF(A1>0.05,\"5.5%\",'Q1 2024'!B3*12.5%)",
             "=$A$1+A$1+$A1+A:A+3:$5+Data!$C5*1E-9", "=SUBTOTAL(109,D2:D40)/365.25"]
    out = []
    for c in [r["formula"] for r in refs] + extra:
        col, row = rng.randint(1, 60), rng.randint(1, 400)
        rows, cols = rng.randint(-3, 9), rng.randint(-3, 9)
        out.append({"formula": c, "col": col, "row": row, "relative": lint.relative(c, col, row),
                    "family": lint.family(c), "numbers": lint.numbers(c),
                    "shift": [rows, cols, lint.shift(c, rows, cols)]})
    return out


def findings() -> list[list[str]]:
    result = lint.lint_file(FIXTURES / "lint" / "mistakes.xlsx")
    return [[f.sheet, f.cell, f.kind, f.fix] for f in result.findings]


def report_data(name: str = "mistakes.xlsx", lang: str = "it") -> dict:
    path = FIXTURES / "lint" / name
    formulas, values, names = lint.read(path)
    return report.data(lint.lint(formulas, values, names), formulas, values, path.name, lang)


def main() -> int:
    data = {"_note": "Written by tests/lint_vectors.py; replayed by tests/js/check_engine.mjs.",
            "formulas": formula_cases(), "mistakes": findings(), "report": report_data(),
            "plan": report_data("plan.xlsx", "en")}
    (FIXTURES / "lint" / "vectors.json").write_text(json.dumps(data, ensure_ascii=False, indent=0) + "\n",
                                                    encoding="utf-8")
    print(f"{len(data['formulas'])} formulas, {len(data['mistakes'])} findings")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
