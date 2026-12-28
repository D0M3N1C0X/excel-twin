"""Writes follow.xlsx: a table, names built on names, a run of sheets, an array that fills three cells, and a formula
stored once and copied. The formulas are those of cases.json, one per row in column A of the Calc sheet. Run
``python tests/fixtures/follow/make.py``; tests/test_follow.py checks that the file is unchanged."""
from __future__ import annotations

import json
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).parent
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NAMES = {
    "Rate": "Data!$F$1", "Doubled": "Rate*Data!$F$2", "Loop": "Loop+1",
    "Dynamic": "OFFSET(Data!$A$1,1,2,COUNTA(Data!$A$2:$A$4),1)",
}


def cases() -> list[tuple[str, list[str], bool]]:
    return [(f, reads, whole) for f, reads, whole in json.loads((HERE / "cases.json").read_text("utf-8"))["cases"]]


def cell(ref: str, value: object = None, formula: str = "", extra: str = "") -> str:
    f = f"<f{extra}>{escape(formula)}</f>" if formula else f"<f{extra}/>" if extra else ""
    if isinstance(value, str):
        return f'<c r="{ref}" t="str">{f}<v>{escape(value)}</v></c>'
    return f'<c r="{ref}">{f}' + (f"<v>{value}</v>" if value is not None else "") + "</c>"


def sheet(rows: dict[int, list[str]], tail: str = "") -> str:
    body = "".join(f'<row r="{r}">{"".join(cells)}</row>' for r, cells in rows.items())
    return f'<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData>{body}</sheetData>{tail}</worksheet>'


def parts() -> dict[str, str]:
    month = sheet({2: [cell("B2", 10)], 3: [cell("B3", 20)]})
    data = sheet({
        1: [cell("A1", "Item"), cell("B1", "Q1"), cell("C1", "Amount"), cell("F1", 0.5)],
        2: [cell("A2", "apples"), cell("B2", 1), cell("C2", 2, "B2*2", ' t="shared" ref="C2:C4" si="0"'), cell("F2", 2),
            cell("H2", 1, "B2:B4", ' t="array" ref="H2:H4"')],
        3: [cell("A3", "pears"), cell("B3", 2), cell("C3", 4, extra=' t="shared" si="0"'), cell("H3", 2)],
        4: [cell("A4", "plums"), cell("B4", 3), cell("C4", 6, extra=' t="shared" si="0"'), cell("H4", 3)],
        5: [cell("A5", "Total"), cell("B5", 6), cell("C5", 12, "SUM(Sales[Amount])")],
    }, '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>')
    calc = sheet({i: [cell(f"A{i}", 0, f[1:])] for i, (f, _, _) in enumerate(cases(), 1)})
    # one row that reads the last cell the array fills, and one that reads a table
    check = sheet({7: [cell("B7", "Last"), cell("D7", 3), cell("E7", 3, "Data!H4"), cell("G7", "Yes")],
                   8: [cell("B8", "Sales"), cell("D8", 12), cell("E8", 12, "SUM(Sales[Amount])"), cell("G8", "Yes")]})
    sheets = {"Jan": month, "Feb": month, "Mar": month, "Data": data, "Calc": calc, "Reconciliation": check}
    book = (f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>'
            + "".join(f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, n in enumerate(sheets, 1))
            + "</sheets><definedNames>"
            + "".join(f'<definedName name="{n}">{escape(t)}</definedName>' for n, t in sorted(NAMES.items()))
            + "</definedNames></workbook>")
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    return {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Default Extension="xml" ContentType="{ct}.worksheet+xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/>'
            f'<Override PartName="/xl/tables/table1.xml" ContentType="{ct}.table+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" '
                       'Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": book,
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{PKG}">' + "".join(
            f'<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)) + "</Relationships>",
        **{f"xl/worksheets/sheet{i}.xml": x for i, x in enumerate(sheets.values(), 1)},
        "xl/worksheets/_rels/sheet4.xml.rels": f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" '
            f'Type="{REL}/table" Target="../tables/table1.xml"/></Relationships>',
        "xl/tables/table1.xml": f'<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A1:C5" '
            'totalsRowCount="1"><tableColumns count="3"><tableColumn id="1" name="Item"/>'
            '<tableColumn id="2" name="Q1"/><tableColumn id="3" name="Amount"/></tableColumns></table>',
    }


def main() -> None:
    with zipfile.ZipFile(HERE / "follow.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts().items():
            info = zipfile.ZipInfo(name, date_time=(2026, 12, 28, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, HEAD + text)


if __name__ == "__main__":
    main()
