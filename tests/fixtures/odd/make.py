"""Writes the small, odd workbooks in this folder: each is a shape found in real files that once broke a reader
(see CHANGELOG 0.4.1). They are built here, byte for byte reproducible, so no third-party file is copied into the
repository. Run ``python tests/fixtures/odd/make.py``; tests/test_odd_files.py checks the output is unchanged."""
from __future__ import annotations

import zipfile
from pathlib import Path
from unittest.mock import patch

HERE = Path(__file__).parent
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
SHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
BOOK_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
SST_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def package(path: Path, parts: dict[str, str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 12, 23, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, HEAD + text)


def standard(book: str, sheet: str, sst: str | None = None, *, root: str = "xl/", sep: str = "/",
             ns: str = MAIN, rel: str = REL) -> dict[str, str]:
    """A minimal package: one workbook, one sheet, shared strings if given, under ``root``."""
    j = root.replace("/", sep)
    types = (f'<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
             f'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
             f'<Override PartName="/{root}workbook.xml" ContentType="{BOOK_CT}"/>'
             f'<Override PartName="/{root}worksheets/sheet1.xml" ContentType="{SHEET_CT}"/>'
             + (f'<Override PartName="/{root}sharedStrings.xml" ContentType="{SST_CT}"/>' if sst else "") + "</Types>")
    book_rels = (f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{rel}/worksheet" '
                 f'Target="worksheets/sheet1.xml"/>'
                 + (f'<Relationship Id="rId2" Type="{rel}/sharedStrings" Target="sharedStrings.xml"/>' if sst else "")
                 + "</Relationships>")
    parts = {"[Content_Types].xml": types,
             "_rels/.rels": f'<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{rel}/officeDocument" '
                            f'Target="{root}workbook.xml"/></Relationships>',
             f"{j}workbook.xml": book.replace("{ns}", ns).replace("{rel}", rel),
             f"{j}_rels{sep}workbook.xml.rels": book_rels,
             f"{j}worksheets{sep}sheet1.xml": sheet.replace("{ns}", ns)}
    if sst:
        parts[f"{j}sharedStrings.xml"] = sst.replace("{ns}", ns)
    return parts


BOOK = ('<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets><sheet name="Model" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>")
SHEET = ('<worksheet xmlns="{ns}"><dimension ref="A1:XFD1048576"/><sheetData>'
         '<row r="1"><c r="A1" t="inlineStr"><is><t>=</t></is></c><c r="B1"><f>1+1</f><v>2</v></c></row>'
         '<row r="2"><c r="A2" t="inlineStr"><is><t>=SUM(1)</t></is></c><c r="B2"><f>B1*3</f><v>6</v></c></row>'
         "</sheetData></worksheet>")
WRITERS = {
    # text cells that start with "=" are text, not formulas; the sheet claims the whole grid as its dimension
    "text_equals.xlsx": standard(BOOK, SHEET),
    # a "x:" prefix on every element, the sheet's relationship id under another prefix, rows and cells without
    # an r attribute, a CDATA string with CRLF, a phonetic run, an ISO date cell and an attribute on <v>
    "prefixed.xlsx": {
        **standard('<x:workbook xmlns:x="{ns}" xmlns:rel="{rel}"><x:sheets><x:sheet name="Model" sheetId="1" '
                   'rel:id="rId1"/></x:sheets></x:workbook>',
                   '<x:worksheet xmlns:x="{ns}"><x:sheetData><x:row><x:c t="s"><x:v>0</x:v></x:c>'
                   '<x:c><x:f>3*4</x:f><x:v xml:space="preserve">12</x:v></x:c></x:row><x:row>'
                   '<x:c t="d"><x:v>2026-12-23</x:v></x:c><x:c t="s"><x:v>1</x:v></x:c></x:row>'
                   "</x:sheetData></x:worksheet>",
                   '<x:sst xmlns:x="{ns}" count="2" uniqueCount="2"><x:si><x:t><![CDATA[a\r\nb & <c>]]></x:t>'
                   '</x:si><x:si><x:r><x:t>Tokyo</x:t></x:r><x:rPh sb="0" eb="1"><x:t>toukyou</x:t></x:rPh>'
                   "</x:si></x:sst>")},
    # part names written with backslashes, the workbook outside xl/
    "backslash.xlsx": standard(BOOK, SHEET, root="book/", sep="\\"),
    # Strict Open XML: other namespaces, which openpyxl reads as an empty workbook
    "strict.xlsx": standard(BOOK, SHEET, ns=STRICT, rel="http://purl.oclc.org/ooxml/officeDocument/relationships"),
    # a ZIP64 archive, as streaming writers make it: the sizes and offsets are in the extra fields
    "zip64.xlsx": standard(BOOK, SHEET),
}


def main() -> None:
    for name, parts in WRITERS.items():
        with patch.object(zipfile, "ZIP64_LIMIT", 0 if name == "zip64.xlsx" else zipfile.ZIP64_LIMIT):
            package(HERE / name, parts)
    # what Excel saves when a workbook has a password: an OLE compound file, not a zip
    (HERE / "encrypted.xlsx").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(504))


if __name__ == "__main__":
    main()
