"""
A workbook as excel-twin needs it: the formulas as written, the values last saved, and what the formulas can point at
(defined names, tables, spilled arrays), read in one pass.

``read`` does not go through openpyxl, which has to open the file twice to give both the formulas and the values and
builds an object for every cell. Each sheet is streamed from the zip through expat, so a sheet's XML is never held in
memory. The package is followed by its relationships, as Excel does: a workbook part under another name, backslashes in
part names, Strict Open XML and prefixed vocabularies read like any other file. web/book.js does the same.

The values are the ones openpyxl gives: a number as int or float, a number in a cell formatted as a date as a
``datetime``, text as ``str``, an error as its text ("#N/A").
"""
from __future__ import annotations

import zipfile
import zlib
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass, field
from pathlib import Path
from typing import IO, Any
from xml.parsers import expat

from ._cells import BOOLEAN, UnreadableWorkbook, not_a_workbook
from .refs import Shared, column_letters, split

Key = tuple[str, str]                    # (SHEET NAME IN UPPER CASE, "A1")


@dataclass(frozen=True)
class Table:
    """A table (Insert > Table): where it is, how many of its rows are headers or totals, and its columns in order."""
    sheet: str
    col1: int
    row1: int
    col2: int
    row2: int
    headers: int
    totals: int
    columns: tuple[str, ...]             # in upper case


@dataclass
class Workbook:
    """What a file holds. Sheets are in workbook order; every key is (SHEET NAME IN UPPER CASE, "A1")."""
    sheets: list[str] = field(default_factory=list)                # as written
    hidden: list[str] = field(default_factory=list)
    formulas: dict[Key, str] = field(default_factory=dict)
    values: dict[Key, object] = field(default_factory=dict)
    #: "NAME", or "SHEET!NAME" for a name local to a sheet -> the text it stands for, without "="
    names: dict[str, str] = field(default_factory=dict)
    tables: dict[str, Table] = field(default_factory=dict)         # by name, in upper case
    #: the first cell of an array formula -> the last cell its result fills
    spills: dict[Key, str] = field(default_factory=dict)
    #: a formula Excel stored as "the same as that cell's" -> that cell
    shared: dict[Key, Key] = field(default_factory=dict)

    @property
    def titles(self) -> dict[str, str]:
        """Sheet names as written, by their name in upper case."""
        return {s.upper(): s for s in self.sheets}


_OFFICE = "/officeDocument"


def _parser(start: Callable[[str, dict[str, str]], None] | None = None,
            end: Callable[[str], None] | None = None,
            text: Callable[[str], None] | None = None) -> expat.XMLParserType:
    p = expat.ParserCreate()
    p.buffer_text = True
    p.buffer_size = 1 << 16

    def doctype(*_: object) -> None:
        raise UnreadableWorkbook("a part of the file declares a document type, which no spreadsheet writes")

    p.StartDoctypeDeclHandler = doctype          # no DTD, so no entity that expands without end
    p.StartElementHandler = start
    p.EndElementHandler = end
    p.CharacterDataHandler = text
    return p


def _local(name: str) -> str:
    return name.rpartition(":")[2]


def _attribute(attrs: Mapping[str, str], name: str) -> str | None:
    """An attribute whatever its prefix (the relationship id is r:id in most files, not in all)."""
    if name in attrs:
        return attrs[name]
    return next((v for k, v in attrs.items() if k.endswith(f":{name}")), None)


class _Package:
    """The zip and its relationships. Part names are matched without case, with / or \\ between folders."""

    def __init__(self, z: zipfile.ZipFile) -> None:
        self.zip = z
        self.parts = {n.replace("\\", "/").lstrip("/").lower(): n for n in z.namelist()}

    def open(self, part: str) -> IO[bytes] | None:
        name = self.parts.get(part.lower())
        return None if name is None else self.zip.open(name)

    def elements(self, part: str) -> list[tuple[str, dict[str, str]]]:
        """Every element of a small part, with its attributes."""
        out: list[tuple[str, dict[str, str]]] = []
        stream = self.open(part)
        if stream is not None:
            with stream:
                _parser(lambda n, a: out.append((_local(n), a))).ParseFile(stream)
        return out

    def relations(self, part: str) -> list[tuple[str, str, str]]:
        """(id, type, target part) of the relationships of ``part`` ("" for the package) inside the package."""
        folder, _, name = part.rpartition("/")
        rels = f"{folder}/_rels/{name}.rels" if folder else f"_rels/{name}.rels"
        return [(a.get("Id", ""), a.get("Type", ""), _target(folder, a.get("Target", "")))
                for n, a in self.elements(rels) if n == "Relationship" and a.get("TargetMode") != "External"]


def _target(folder: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    parts = [p for p in folder.split("/") if p]
    for segment in target.split("/"):
        if segment == "..":
            del parts[-1:]
        elif segment not in ("", "."):
            parts.append(segment)
    return "/".join(parts)


def _strings(stream: IO[bytes]) -> list[str]:
    """The shared strings: the text of each item's runs, without the phonetic guides East Asian files carry."""
    out: list[str] = []
    buffer: list[str] = []
    keep = [False, 0]                            # inside a <t>, depth of <rPh>

    def start(name: str, _: dict[str, str]) -> None:
        name = _local(name)
        if name == "si":
            buffer.clear()
        elif name == "rPh":
            keep[1] += 1
        elif name == "t":
            keep[0] = not keep[1]

    def end(name: str) -> None:
        name = _local(name)
        if name == "t":
            keep[0] = False
        elif name == "rPh":
            keep[1] -= 1
        elif name == "si":
            # "_x005F_" stands for an underscore before something that looks like an escape: undone as openpyxl does
            out.append("".join(buffer).replace("x005F_", ""))

    def text(data: str) -> None:
        if keep[0]:
            buffer.append(data)

    _parser(start, end, text).ParseFile(stream)
    return out


def _date_styles(elements: Iterable[tuple[str, dict[str, str]]]) -> tuple[set[str], set[str]]:
    """The cell styles (as the s attribute writes them) that show a number as a date, and those that show a duration."""
    from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format, is_timedelta_format
    custom: dict[int, str] = {}
    dates: set[str] = set()
    durations: set[str] = set()
    inside, n = False, 0
    for name, a in elements:
        if name == "numFmt" and a.get("numFmtId", "").isdigit():
            custom.setdefault(int(a["numFmtId"]), a.get("formatCode", ""))
        elif name in ("cellXfs", "cellStyleXfs", "cellStyles", "dxfs"):
            inside = name == "cellXfs"
        elif name == "xf" and inside:
            fid = int(a.get("numFmtId") or 0)
            code = custom.get(fid) or BUILTIN_FORMATS.get(fid)
            if is_date_format(code):
                dates.add(str(n))
            if is_timedelta_format(code):
                durations.add(str(n))
            n += 1
    return dates, durations


def _number(raw: str) -> int | float | str:
    try:
        return float(raw) if "." in raw or "E" in raw or "e" in raw else int(raw)
    except ValueError:
        try:
            return float(raw)                    # INF and NAN, as some writers leave them
        except ValueError:
            return raw


def _iso(raw: str) -> object:
    from openpyxl.utils.datetime import from_ISO8601
    try:
        value: object = from_ISO8601(raw)
    except ValueError:
        return raw
    return value


class _Dates:
    def __init__(self, dates: set[str], durations: set[str], from_1904: bool) -> None:
        from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel
        self.styles, self.durations = dates, durations
        self.epoch = MAC_EPOCH if from_1904 else WINDOWS_EPOCH
        self.convert = from_excel

    def __call__(self, value: int | float, style: str) -> object:
        try:
            date: object = self.convert(value, self.epoch, timedelta=style in self.durations)
        except (OverflowError, ValueError):
            return value                         # no date stands for it (-1, 1E9): Excel shows ####, not an error
        return date


def _read_sheet(stream: IO[bytes], sheet: str, book: Workbook, strings: list[str], dates: _Dates) -> None:
    formulas, values, shared = book.formulas, book.values, book.shared
    masters: dict[str, tuple[Key, Shared]] = {}
    tags: dict[str, str] = {}                    # element name as written -> without its prefix
    date_styles = dates.styles
    row = 0
    ref = kind = style = ""
    raw: str | None = None                       # the text of <v>
    inline: list[str] | None = None
    f_attrs: dict[str, str] | None = None
    f_text = ""
    buffer: list[str] = []
    wanted = phonetic = active = False

    def start(name: str, a: dict[str, str]) -> None:
        nonlocal row, ref, kind, style, raw, inline, f_attrs, f_text, wanted, phonetic, active
        tag = tags.get(name)
        if tag is None:
            tag = tags[name] = _local(name)
        if not active:
            active = tag == "sheetData"
        elif tag == "c":
            at = a.get("r")
            if at:
                ref = at if at.isalnum() and at.isupper() else at.replace("$", "").upper()
            else:                                # a cell without an address follows the one before it
                ref = f"{column_letters(split(ref)[0] + 1 if ref else 1)}{row}"
            kind = a.get("t", "n")
            style = a.get("s", "0")
            raw = inline = f_attrs = None
            f_text = ""
        elif tag == "v" or tag == "f" or tag == "t":
            buffer.clear()
            wanted = not phonetic
            if tag == "f":
                f_attrs = a
        elif tag == "row":
            r = a.get("r")
            row = int(float(r)) if r else row + 1
            ref = ""
        elif tag == "is":
            inline = []
        elif tag == "rPh":
            phonetic = True

    def text(data: str) -> None:
        if wanted:
            buffer.append(data)

    def end(name: str) -> None:
        nonlocal raw, f_text, wanted, phonetic, active
        tag = tags[name]
        if not active:
            return
        if tag == "c":
            key = (sheet, ref)
            if f_attrs is not None:
                form = f_attrs.get("t")
                formula = f"={f_text}" if f_text else ""
                if form == "shared":
                    si = f_attrs.get("si", "")
                    if formula:
                        masters[si] = key, Shared(formula, ref)
                    elif si in masters:
                        first, master = masters[si]
                        formula = master.at(ref)
                        shared[key] = first
                elif form == "array" and formula:
                    last = f_attrs.get("ref", "").rpartition(":")[2].replace("$", "")
                    if last and last != ref:
                        book.spills[key] = last
                elif form == "dataTable":        # a what-if table: Excel fills it, no formula to read
                    formula = ""
                if formula and not BOOLEAN.fullmatch(formula):
                    formulas[key] = formula
            value: object
            if inline is not None and kind == "inlineStr":
                value = "".join(inline)
            elif raw is None or raw == "":
                return
            elif kind == "n":
                value = _number(raw)
                if style in date_styles and not isinstance(value, str):
                    value = dates(value, style)
            elif kind == "s":
                try:
                    value = strings[int(raw)]
                except (IndexError, ValueError):
                    value = ""
            elif kind == "b":
                value = raw.strip().lower() in ("1", "true")
            elif kind == "d":
                value = _iso(raw)
            else:
                value = raw
            values[key] = value
        elif tag == "v":
            raw = "".join(buffer)
            wanted = False
        elif tag == "f":
            f_text = "".join(buffer)
            wanted = False
        elif tag == "t":
            if inline is not None and wanted:
                inline.append("".join(buffer))
            wanted = False
        elif tag == "rPh":
            phonetic = False
        elif tag == "sheetData":
            active = False

    _parser(start, end, text).ParseFile(stream)


def _tables(package: _Package, part: str, sheet: str, book: Workbook) -> None:
    for _, kind, target in package.relations(part):
        if not kind.endswith("/table"):
            continue
        elements = package.elements(target)
        head = next((a for n, a in elements if n == "table"), None)
        if head is None or not head.get("ref"):
            continue
        a, _, b = head["ref"].replace("$", "").partition(":")
        try:
            (c1, r1), (c2, r2) = split(a), split(b or a)
        except ValueError:
            continue
        table = Table(sheet, c1, r1, c2, r2, int(head.get("headerRowCount") or 1), int(head.get("totalsRowCount") or 0),
                      tuple(a.get("name", "").upper() for n, a in elements if n == "tableColumn"))
        for name in {head.get("displayName"), head.get("name")}:
            if name:
                book.tables[name.upper()] = table


def _names(package: _Package, part: str, sheets: list[str], book: Workbook) -> None:
    """The defined names, but for the ones Excel keeps for itself (print areas, filters)."""
    state: dict[str, Any] = {"key": None}
    buffer: list[str] = []

    def start(name: str, a: dict[str, str]) -> None:
        if _local(name) == "definedName":
            buffer.clear()
            own, local = a.get("name", ""), a.get("localSheetId", "")
            key = own.upper()
            if local.isdigit() and int(local) < len(sheets):
                key = f"{sheets[int(local)].upper()}!{key}"
            state["key"] = key if own and not own.startswith("_xlnm.") else None

    def end(name: str) -> None:
        if _local(name) == "definedName" and state["key"]:
            book.names[state["key"]] = "".join(buffer).strip()
            state["key"] = None

    stream = package.open(part)
    if stream is not None:
        with stream:
            _parser(start, end, lambda t: buffer.append(t) if state["key"] else None).ParseFile(stream)


def _read(package: _Package, name: str) -> Workbook:
    main = next((t for _, kind, t in package.relations("") if kind.endswith(_OFFICE)), "xl/workbook.xml")
    elements = package.elements(main)
    if not elements:
        raise UnreadableWorkbook(f"{name} holds no workbook: it is a zip archive, but not an .xlsx file")
    relations = package.relations(main)
    by_id = {i: (kind, target) for i, kind, target in relations}
    by_kind = {kind.rpartition("/")[2]: target for _, kind, target in relations}
    strings: list[str] = []
    stream = package.open(by_kind.get("sharedStrings", "xl/sharedStrings.xml"))
    if stream is not None:
        with stream:
            strings = _strings(stream)
    from_1904 = any(n == "workbookPr" and a.get("date1904") in ("1", "true") for n, a in elements)
    dates = _Dates(*_date_styles(package.elements(by_kind.get("styles", "xl/styles.xml"))), from_1904)
    book = Workbook()
    listed: list[str] = []                       # every sheet, chart sheets too: a local name counts them
    for tag, a in elements:
        if tag != "sheet":
            continue
        title = a.get("name", "")
        listed.append(title)
        kind, target = by_id.get(_attribute(a, "id") or "", ("", ""))
        stream = package.open(target) if kind.endswith(("/worksheet", "acrosheet")) else None
        if stream is None:
            continue
        book.sheets.append(title)
        if a.get("state", "visible") != "visible":
            book.hidden.append(title)
        with stream:
            _read_sheet(stream, title.upper(), book, strings, dates)
        _tables(package, target, title.upper(), book)
    _names(package, main, listed, book)
    return book


def read(path: str | Path) -> Workbook:
    """The workbook at ``path``. A file that cannot be read raises ``UnreadableWorkbook`` with the reason."""
    p = Path(path)
    not_a_workbook(p)
    try:
        with zipfile.ZipFile(p) as z:
            return _read(_Package(z), p.name)
    except UnreadableWorkbook as e:
        raise UnreadableWorkbook(str(e) if p.name in str(e) else f"{p.name}: {e}") from None
    except (zipfile.BadZipFile, zlib.error, expat.ExpatError, EOFError, NotImplementedError, RuntimeError, ValueError,
            OverflowError) as e:
        raise UnreadableWorkbook(f"{p.name} is damaged ({e}). Opening it in Excel or LibreOffice and saving it again "
                                 "as .xlsx usually fixes this") from e

