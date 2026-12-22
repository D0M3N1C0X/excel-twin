"""Reading cells with openpyxl's read-only mode, safely and the same way in every module."""
import re
from collections.abc import Iterator
from typing import Any

# LibreOffice saves a TRUE or FALSE typed into a cell as the formula =TRUE() or =FALSE(): a constant, not a formula.
BOOLEAN = re.compile(r"=(TRUE|FALSE)\(\)", re.I)


def cells(ws: Any) -> Iterator[Any]:  # noqa: ANN401 - openpyxl's sheets and cells share no type
    """Every cell the sheet's XML holds. The dimension a file declares is not trusted: some writers declare
    A1:XFD1048576 for a sheet of ten cells, and read-only mode would pad every row to it."""
    if hasattr(ws, "reset_dimensions"):
        ws.reset_dimensions()
    rows = ws.iter_rows()
    while True:
        try:                                      # read-only mode parses as it goes: a damaged cell fails here
            row = next(rows)
        except StopIteration:
            return
        except (KeyError, ValueError, TypeError) as e:
            raise UnreadableWorkbook(f"openpyxl cannot read sheet {ws.title!r} ({e}). Opening the file in Excel or "
                                     "LibreOffice and saving it again as .xlsx usually fixes this") from e
        for cell in row:
            if getattr(cell, "coordinate", None) is not None:
                yield cell


def formula(cell: Any) -> str | None:  # noqa: ANN401
    """The cell's formula as written, "=..." , or None. Text that starts with "=" is text, not a formula; an empty
    formula and LibreOffice's =TRUE() / =FALSE() constants are not formulas either."""
    from openpyxl.worksheet.formula import ArrayFormula
    v = cell.value
    if isinstance(v, ArrayFormula):
        v = v.text
    elif cell.data_type != "f":
        return None
    if not isinstance(v, str) or not v.startswith("=") or v == "=" or BOOLEAN.fullmatch(v):
        return None
    return v


STRICT = b"http://purl.oclc.org/ooxml/spreadsheetml/main"


class UnreadableWorkbook(ValueError):
    """A file excel-twin cannot read, with a reason a person can act on."""


def check_readable(path: Any) -> None:  # noqa: ANN401 - a str or a Path
    """Refuse, with a plain reason, a file that would otherwise fail deep inside openpyxl or, worse, read as empty."""
    import zipfile
    from pathlib import Path
    p = Path(path)
    with p.open("rb") as f:
        head = f.read(8)
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise UnreadableWorkbook(f"{p.name} is password-protected or in the old .xls format: "
                                 "save it as an Excel Workbook (.xlsx) without a password")
    if not zipfile.is_zipfile(p):
        raise UnreadableWorkbook(f"{p.name} is not an .xlsx file (an .xlsx is a zip archive)")
    with zipfile.ZipFile(p) as z:
        names = {n.lower(): n for n in z.namelist()}
        part = names.get("xl/workbook.xml")
        if part is None:
            raise UnreadableWorkbook(f"{p.name} keeps its workbook somewhere other than xl/workbook.xml, which "
                                     "openpyxl does not read: open it in Excel or LibreOffice and save it again as "
                                     ".xlsx (the browser demo reads it as it is)")
        if STRICT in z.read(part)[:2000]:
            raise UnreadableWorkbook(f"{p.name} is saved as Strict Open XML, which openpyxl reads as empty: "
                                     "save it as an Excel Workbook (.xlsx)")


def load(path: Any, **options: Any) -> Any:  # noqa: ANN401
    """openpyxl's load_workbook, after check_readable, with its failures on damaged files given a plain reason."""
    import zipfile

    from openpyxl import load_workbook
    check_readable(path)
    try:
        return load_workbook(path, **options)
    except (zipfile.BadZipFile, KeyError, OSError, ValueError, TypeError) as e:
        raise UnreadableWorkbook(f"openpyxl cannot read {getattr(path, 'name', path)} ({e}). Opening it in Excel or "
                                 "LibreOffice and saving it again as .xlsx usually fixes this") from e
