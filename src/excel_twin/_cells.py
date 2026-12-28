"""What every reader needs to know about a file before reading it."""
import re
import zipfile
from pathlib import Path

# LibreOffice saves a TRUE or FALSE typed into a cell as the formula =TRUE() or =FALSE(): a constant, not a formula.
BOOLEAN = re.compile(r"=(TRUE|FALSE)\(\)", re.I)


class UnreadableWorkbook(ValueError):
    """A file excel-twin cannot read, with a reason a person can act on."""


def not_a_workbook(path: Path) -> None:
    """Refuse, with a plain reason, a file that is no .xlsx at all."""
    with path.open("rb") as f:
        head = f.read(8)
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise UnreadableWorkbook(f"{path.name} is password-protected or in the old .xls format: "
                                 "save it as an Excel Workbook (.xlsx) without a password")
    if not zipfile.is_zipfile(path):
        raise UnreadableWorkbook(f"{path.name} is not an .xlsx file (an .xlsx is a zip archive)")
