"""Writes tests/fixtures/lint/mistakes.xlsx: a small order sheet with one of each mistake `excel-twin lint` looks for,
and the look-alikes it must leave alone, with cached values as Excel saves them. Built here byte for byte, like
tests/fixtures/odd/. Run ``python tests/fixtures/lint/make.py``; tests/test_lint.py checks the output is unchanged."""
from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent / "odd"))
from make import BOOK, HEAD, package, standard  # noqa: E402, F401 - HEAD for tests/test_lint.py

# (cell, formula or None, cached value)
CELLS: list[tuple[str, str | None, object]] = [("A1", None, "Item"), ("B1", None, "Qty"), ("C1", None, "Price"),
                                               ("D1", None, "Amount"), ("E1", None, "With VAT")]
QTY = [3, 5, 2, 8, 1, 4, 6]
PRICE = [10.0, 12.5, 7.0, 3.0, 20.0, 9.5, 4.0]
for i, (q, p) in enumerate(zip(QTY, PRICE, strict=True)):
    r = i + 2
    CELLS += [(f"A{r}", None, f"Line {i + 1}"), (f"B{r}", None, q), (f"C{r}", None, p)]
    if r == 3:
        CELLS.append((f"D{r}", f"B{r}*C{r - 1}", q * PRICE[i - 1]))         # inconsistent: a reference one row up
    elif r == 6:
        CELLS.append((f"D{r}", None, q * p))                               # pasted: the result typed over its formula
    else:
        CELLS.append((f"D{r}", f"B{r}*C{r}", q * p))
    CELLS.append((f"E{r}", f"D{r}*1.22", round(q * p * 1.22, 10)))          # hardcoded: a VAT rate in every formula
amounts = [q * p for q, p in zip(QTY, PRICE, strict=True)]
amounts[1] = QTY[1] * PRICE[0]
CELLS += [("A9", None, "Total"), ("D9", "SUM(D2:D7)", sum(amounts[:6])),   # short_total: leaves out D8
          ("E9", "SUM(E2:E8)", 0.0),
          ("A10", None, "Share of line 1"), ("D10", "D2/D9", amounts[0] / sum(amounts[:6])),   # a ratio: left alone
          ("A11", None, "Check"), ("D11", "1/(B11)", "#DIV/0!")]           # error


def sheet_xml() -> str:
    rows: dict[int, list[str]] = {}
    for cell, f, v in CELLS:
        r = int("".join(ch for ch in cell if ch.isdigit()))
        if isinstance(v, str) and f is None:
            xml = f'<c r="{cell}" t="inlineStr"><is><t>{v}</t></is></c>'
        elif isinstance(v, str):
            xml = f'<c r="{cell}" t="e"><f>{f}</f><v>{v}</v></c>'
        else:
            xml = f'<c r="{cell}">' + (f"<f>{f}</f>" if f else "") + f"<v>{v!r}</v></c>"
        rows.setdefault(r, []).append(xml)
    body = "".join(f'<row r="{r}">{"".join(c)}</row>' for r, c in sorted(rows.items()))
    return f'<worksheet xmlns="{{ns}}"><sheetData>{body}</sheetData></worksheet>'


def main() -> None:
    package(HERE / "mistakes.xlsx", standard(BOOK.replace("Model", "Orders"), sheet_xml()))


if __name__ == "__main__":
    main()
