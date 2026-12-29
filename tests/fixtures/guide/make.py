"""Writes tests/fixtures/guide/shop.xlsx: three small sheets (what was sold, the sums, the summary) with what the guide
has to put into words: labels above and beside, dates, a percentage, copied formulas, a lookup, conditions, a sheet that
reads another, a result nobody reads and a number nobody uses. Built byte for byte, like tests/fixtures/odd/. Run
``python tests/fixtures/guide/make.py``; tests/test_explain.py checks the output is unchanged."""
from __future__ import annotations

import sys
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent / "odd"))
from make import MAIN, PKG, REL, SHEET_CT, package, standard  # noqa: E402

STYLE_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
STYLES = (f'<styleSheet xmlns="{MAIN}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills>'
          '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2">'
          '<xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>')
QTY, PRICE = [3, 5, 2, 8, 1], [10.0, 12.5, 10.0, 7.25, 12.5]
ITEMS = ["Tea", "Coffee", "Tea", "Cocoa", "Coffee"]
AMOUNT = [q * p for q, p in zip(QTY, PRICE, strict=True)]
DATE = 1
Cell = tuple[str, str | None, object]

SALES: list[Cell] = [(f"{c}1", None, t) for c, t in zip("ABCDEF", ["Day", "Item", "Pieces", "Price", "Amount", "Size"],
                                                        strict=True)]
for i in range(5):
    r = i + 2
    SALES += [(f"A{r}", None, (46000 + i, DATE)), (f"B{r}", None, ITEMS[i]), (f"C{r}", None, QTY[i]),
              (f"D{r}", f"VLOOKUP(B{r},Settings!$A$6:$B$8,2,FALSE)", PRICE[i]), (f"E{r}", f"C{r}*D{r}", AMOUNT[i]),
              (f"F{r}", f'IF(AND(C{r}>=Settings!$B$2,E{r}<>0),"big","small")', "big" if QTY[i] >= 5 else "small")]
SETTINGS: list[Cell] = [
    ("A1", None, "VAT rate"), ("B1", None, 0.22), ("A2", None, "Big order from"), ("B2", None, 5),
    ("A3", None, "Counted from"), ("B3", None, (46001, DATE)), ("A5", None, "Item"), ("B5", None, "Price list"),
    ("A6", None, "Tea"), ("B6", None, 10), ("A7", None, "Coffee"), ("B7", None, 12.5), ("A8", None, "Cocoa"),
    ("B8", None, 7.25), ("D1", None, "Old rate"), ("E1", None, 0.2)]
net = sum(AMOUNT[1:])
SUMMARY: list[Cell] = [
    ("A1", None, "Sales since the first day"), ("B1", 'SUMIFS(Sales!E2:E6,Sales!A2:A6,">="&Settings!B3)', net),
    ("A2", None, "VAT"), ("B2", "ROUND(B1*Settings!B1,2)", round(net * 0.22, 2)),
    ("A3", None, "To pay"), ("B3", "B1+B2", net + round(net * 0.22, 2)),
    ("A4", None, "Average order"), ("B4", "IFERROR(B1/COUNT(Sales!E2:E6),0)", net / 5)]
SHEETS = {"Sales": SALES, "Settings": SETTINGS, "Summary": SUMMARY}


def sheet_xml(cells: list[Cell]) -> str:
    rows: dict[int, list[str]] = {}
    for cell, f, v in cells:
        style = ""
        if isinstance(v, tuple):
            v, style = v[0], f' s="{v[1]}"'
        formula = f"<f>{escape(f)}</f>" if f else ""
        if isinstance(v, str) and not f:
            xml = f'<c r="{cell}" t="inlineStr"><is><t>{escape(v)}</t></is></c>'
        elif isinstance(v, str):
            xml = f'<c r="{cell}" t="str">{formula}<v>{escape(v)}</v></c>'
        else:
            xml = f'<c r="{cell}"{style}>{formula}<v>{v!r}</v></c>'
        rows.setdefault(int(cell[1:]), []).append(xml)
    body = "".join(f'<row r="{r}">{"".join(c)}</row>' for r, c in sorted(rows.items()))
    return f'<worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>'


def main() -> None:
    names = list(SHEETS)
    book = (f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            + "".join(f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, n in enumerate(names, 1))
            + "</sheets></workbook>")
    parts = standard(book, sheet_xml(SALES))
    over = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="{SHEET_CT}"/>' for i in (2, 3))
    over += f'<Override PartName="/xl/styles.xml" ContentType="{STYLE_CT}"/></Types>'
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", over)
    parts["xl/_rels/workbook.xml.rels"] = (
        f'<Relationships xmlns="{PKG}">'
        + "".join(f'<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>'
                  for i in (1, 2, 3))
        + f'<Relationship Id="rId4" Type="{REL}/styles" Target="styles.xml"/></Relationships>')
    parts["xl/worksheets/sheet2.xml"], parts["xl/worksheets/sheet3.xml"] = sheet_xml(SETTINGS), sheet_xml(SUMMARY)
    parts["xl/styles.xml"] = STYLES
    package(HERE / "shop.xlsx", parts)


if __name__ == "__main__":
    main()
