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


def rule_cases() -> list[dict]:
    """Small sheets for the rules the fixtures do not reach: what is left alone, and errors counted once."""
    def col(c: str, f: str, rows: range, **odd: str) -> dict[str, str]:
        return {f"{c}{r}": f.format(r=r, p=r - 1) for r in rows} | odd
    cases: list[tuple[dict[str, str], dict[str, object]]] = [
        ({k: f for k, f in col("A", "=A{p}+1", range(3, 20)).items() if k != "A10"}, {"A10": 45000}),
        (col("A", "=A{p}+1", range(3, 20), A10="=A9+3"), {}),
        ({k: f for k, f in col("A", "=A{p}*1.02", range(3, 20)).items() if k != "A10"}, {"A10": 7}),
        (col("A", "=-5000*31", range(3, 20), A10="=-5000*30"), {}),
        ({k: f for k, f in col("A", "=#REF!", range(3, 20)).items() if k != "A10"}, {"A10": 7}),
        (col("C", "=B{r}*0.9", range(2, 40), C9="=B9*0.8", C17="=B17*0.8", C25="=B25*0.8"), {}),
        (col("C", "=B{r}*0.9", range(2, 40), C9="=B9*0.8", C17="=B17*0.8", C25="=B25*0.8", C33="=B33*0.8"), {}),
        (col("C", "=A{r}/B{r}", range(2, 8), C9="=SUM(C2:C7)", D1="=C9*2"),
         dict.fromkeys(("C3", "C5", "C6", "C9", "D1"), "#DIV/0!")),
        ({"A1": "=B1", "B1": "=A1"}, {"A1": "#REF!", "B1": "#REF!"}),
    ]
    out = []
    for formulas, values in cases:
        found = lint.lint({("S", k): f for k, f in formulas.items()}, {("S", k): v for k, v in values.items()})
        out.append({"formulas": formulas, "values": values, "inherited": found.inherited,
                    "findings": [[f.cell, f.kind, f.detail, f.fix, list(f.copies)] for f in found.findings]})
    return out


def main() -> int:
    data = {"_note": "Written by tests/lint_vectors.py; replayed by tests/js/check_engine.mjs.",
            "formulas": formula_cases(), "rules": rule_cases(), "mistakes": findings(), "report": report_data(),
            "plan": report_data("plan.xlsx", "en")}
    (FIXTURES / "lint" / "vectors.json").write_text(json.dumps(data, ensure_ascii=False, indent=0) + "\n",
                                                    encoding="utf-8")
    print(f"{len(data['formulas'])} formulas, {len(data['mistakes'])} findings")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
