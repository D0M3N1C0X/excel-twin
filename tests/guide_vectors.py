"""
Writes tests/fixtures/guide/vectors.json, which tests/js/check_engine.mjs replays with web/words.js and web/explain.js:
the 880 portfolio formulas of js_vectors.json and one of each kind of formula put into words, in both languages, and
the guide to five workbooks. tests/test_explain.py checks offline that the file still agrees with the package.

    python tests/guide_vectors.py
"""
import json
from pathlib import Path

from excel_twin import explain, workbook
from excel_twin.words import say, tree

HERE = Path(__file__).resolve().parent
FIXTURES = HERE / "fixtures"
BOOKS = ["guide/shop.xlsx", "lint/plan.xlsx", "lint/mistakes.xlsx", "follow/follow.xlsx", "example.xlsx"]
KINDS = [
    "=A1", "=-A1", "=A1%", "=2^A1", "=(A1+B1)*C1", "=A1/(B1/C1)", "=A1-(B1-C1)", "=A1&\" \"&B1", "=A1>=B1", "=A1<>\"\"",
    "=SUM(A1:A9)", "=SUM(A1:A9,B1)", "=AVERAGE(A1:A9)", "=MAX(0,A1)", "=MIN(A1:A9)", "=COUNT(A1:A9)", "=COUNTA(A1:A9)",
    "=ROUND(A1*B1,2)", "=ROUND(A1,0)", "=ROUNDUP(A1,-3)", "=ROUNDDOWN(A1,1)", "=INT(A1)", "=ABS(A1)", "=SQRT(A1)",
    "=IF(A1>0,B1,C1)", "=IF(A1=\"\",\"\",B1)", "=IF(AND(A1>0,B1<5),1,0)", "=IF(OR(A1=\"x\",NOT(B1)),1,0)", "=IF(A1,1)",
    "=IF(A1>0,IF(B1>0,1,2),3)", "=IFERROR(A1/B1,0)", "=IFERROR(A1/B1,\"\")", "=COUNTIF(A1:A9,\"yes\")",
    "=COUNTIF(A1:A9,\">\"&B1)", "=COUNTIFS(A1:A9,\"a\",B1:B9,\"<>b\")", "=SUMIF(A1:A9,\">5\",B1:B9)",
    "=SUMIF(A1:A9,\">5\")", "=SUMIFS(C1:C9,A1:A9,B1,B1:B9,\"<=3\")", "=AVERAGEIF(A1:A9,B1,C1:C9)",
    "=VLOOKUP(A1,B1:D9,3,FALSE)", "=VLOOKUP(A1,B1:D9,3)", "=HLOOKUP(A1,B1:D9,2,0)", "=XLOOKUP(A1,B1:B9,C1:C9)",
    "=INDEX(B1:B9,MATCH(A1,C1:C9,0))", "=MATCH(A1,C1:C9,0)",
    "=MATCH(A1,C1:C9)", "=MATCH(A1,C1:C9,-1)", "=INDEX(B1:B9,MATCH(A1,C1:C9,1))", "=VLOOKUP(A1,B1:D9,3,TRUE)",
    "=VLOOKUP(A1,B1:D9,3,E1)", "=VLOOKUP(A1,B1:D9,3,)", "=SUBTOTAL(9,A1:A9)", "=SUMPRODUCT(A1:A9,B1:B9)",
    "=SUMPRODUCT((A1:A9=B1)*C1:C9)", "=TODAY()", "=YEAR(A1)", "=DATE(2026,1,31)", "=LEFT(A1,3)", "=TEXT(A1,\"0.0%\")",
    "=PMT(A1/12,B1,-C1)", "=MYOWN(A1)", "=SUM(", "=A1+", "={1,2;3,4}", "=1.5E-3*A1", "=TRUE", "=#REF!+1", "",
]


def wording() -> list[list[object]]:
    refs = json.loads((FIXTURES / "js_vectors.json").read_text(encoding="utf-8"))["references"]
    out: list[list[object]] = []
    for f in KINDS + [r["formula"] for r in refs]:
        node = tree(f, lambda m: ["ref", "label", "X", ""])
        out.append([f, node and [say(node, "en"), say(node, "it")]])
    return out


def guides() -> dict[str, dict[str, object]]:
    out: dict[str, dict[str, object]] = {}
    for name in BOOKS:
        path = FIXTURES / name
        facts = explain.explain(workbook.read(path), path.name)
        out[name] = {"facts": facts}
        for lang in ("en", "it"):                 # without the style: words.json is compared apart
            page = explain.html(explain.document(facts, lang), lang)
            out[name][lang] = page[page.index("<body>"):]
    return out


def main() -> int:
    data = {"_note": "Written by tests/guide_vectors.py; replayed by tests/js/check_engine.mjs.",
            "wording": wording(), "guides": guides()}
    (FIXTURES / "guide" / "vectors.json").write_text(json.dumps(data, ensure_ascii=False, indent=0) + "\n",
                                                     encoding="utf-8")
    print(f"{len(data['wording'])} formulas, {len(data['guides'])} guides")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
