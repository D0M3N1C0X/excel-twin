"""
Plant one known error in a formula, the way people make them, to measure what a check can see.

Each operator takes a formula and a random generator and returns the changed formula, or None when the formula
has nothing it can change. The kinds follow the spreadsheet error literature (Panko; Rajalingham et al.): a range
that stops one row short, a reference one row off, the wrong operator, a mistyped constant, a comparison that
includes its boundary, a rounding that went missing, and a value pasted over its formula.

The formula is split with openpyxl's tokenizer, so strings, sheet names and exponents are never touched.
"""
import datetime
import random
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from xml.sax.saxutils import escape, unescape

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import Token

Operator = Callable[[str, random.Random], str | None]

_CELL = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)$")
_SWAP = {"+": "-", "-": "+", "*": "/", "/": "*"}
_COMPARE = {"<": "<=", "<=": "<", ">": ">=", ">=": ">"}


def _tokens(formula: str) -> list[Token]:
    return list(Tokenizer(formula).items)


def _join(tokens: list[Token]) -> str:
    return "=" + "".join(str(t.value) for t in tokens)


def _pick(rng: random.Random, tokens: list[Token], keep: Callable[[Token], bool]) -> int | None:
    found = [i for i, t in enumerate(tokens) if keep(t)]
    return rng.choice(found) if found else None


def _split(ref: str) -> tuple[str, str]:
    """'Sheet'!A1:B2 -> ("'Sheet'!", "A1:B2")."""
    if "!" in ref:
        sheet, _, cells = ref.rpartition("!")
        return sheet + "!", cells
    return "", ref


def range_short(formula: str, rng: random.Random) -> str | None:
    """A range over several rows stops one row early: SUM(B2:B40) becomes SUM(B2:B39)."""
    tokens = _tokens(formula)

    def multi_row(t: Token) -> bool:
        if t.type != Token.OPERAND or t.subtype != Token.RANGE or ":" not in t.value:
            return False
        a, b = _split(t.value)[1].split(":", 1)
        ma, mb = _CELL.match(a), _CELL.match(b)
        return bool(ma and mb and int(mb.group(4)) > int(ma.group(4)))

    i = _pick(rng, tokens, multi_row)
    if i is None:
        return None
    sheet, cells = _split(tokens[i].value)
    a, b = cells.split(":", 1)
    m = _CELL.match(b)
    assert m is not None
    tokens[i].value = f"{sheet}{a}:{m.group(1)}{m.group(2)}{m.group(3)}{int(m.group(4)) - 1}"
    return _join(tokens)


def ref_shift(formula: str, rng: random.Random) -> str | None:
    """A single-cell reference points one row down: =C5 becomes =C6."""
    tokens = _tokens(formula)
    i = _pick(rng, tokens, lambda t: t.type == Token.OPERAND and t.subtype == Token.RANGE
              and ":" not in t.value and bool(_CELL.match(_split(t.value)[1])))
    if i is None:
        return None
    sheet, cell = _split(tokens[i].value)
    m = _CELL.match(cell)
    assert m is not None
    tokens[i].value = f"{sheet}{m.group(1)}{m.group(2)}{m.group(3)}{int(m.group(4)) + 1}"
    return _join(tokens)


def operator_swap(formula: str, rng: random.Random) -> str | None:
    """An arithmetic operator is the wrong one: + and - trade places, so do * and /."""
    tokens = _tokens(formula)
    i = _pick(rng, tokens, lambda t: t.type == Token.OP_IN and t.value in _SWAP)
    if i is None:
        return None
    tokens[i].value = _SWAP[tokens[i].value]
    return _join(tokens)


def constant_nudge(formula: str, rng: random.Random) -> str | None:
    """A number typed into the formula is off by ten per cent: 0.25 becomes 0.275, 12 becomes 13.2."""
    tokens = _tokens(formula)
    i = _pick(rng, tokens, lambda t: t.type == Token.OPERAND and t.subtype == Token.NUMBER
              and float(t.value) != 0)
    if i is None:
        return None
    tokens[i].value = f"{float(tokens[i].value) * 1.1:.12G}"
    return _join(tokens)


def comparison_flip(formula: str, rng: random.Random) -> str | None:
    """A comparison includes or excludes its boundary by mistake: < becomes <=, >= becomes >."""
    tokens = _tokens(formula)
    i = _pick(rng, tokens, lambda t: t.type == Token.OP_IN and t.value in _COMPARE)
    if i is None:
        return None
    tokens[i].value = _COMPARE[tokens[i].value]
    return _join(tokens)


def round_dropped(formula: str, rng: random.Random) -> str | None:
    """A ROUND is lost: ROUND(x, 2) becomes (x)."""
    tokens = _tokens(formula)
    opens = [i for i, t in enumerate(tokens) if t.type == Token.FUNC and t.subtype == Token.OPEN
             and t.value.upper() == "ROUND("]
    if not opens:
        return None
    start = rng.choice(opens)
    depth, sep = 0, None
    for j in range(start + 1, len(tokens)):
        t = tokens[j]
        if t.subtype == Token.OPEN:
            depth += 1
        elif t.subtype == Token.CLOSE:
            if depth == 0:
                if sep is None:  # pragma: no cover - ROUND always has two arguments
                    return None
                kept = tokens[start + 1:sep]
                return _join(tokens[:start] + [Token("(", Token.PAREN, Token.OPEN)] + kept
                             + [Token(")", Token.PAREN, Token.CLOSE)] + tokens[j + 1:])
            depth -= 1
        elif t.type == Token.SEP and t.subtype == Token.ARG and depth == 0:
            sep = j
    return None  # pragma: no cover - unbalanced formulas do not reach here


OPERATORS: dict[str, Operator] = {
    "range_short": range_short,
    "ref_shift": ref_shift,
    "operator_swap": operator_swap,
    "constant_nudge": constant_nudge,
    "comparison_flip": comparison_flip,
    "round_dropped": round_dropped,
}
# A pasted value has no operator on the text: the formula is replaced by the number it shows today.
PASTED_VALUE = "pasted_value"
KINDS = (*OPERATORS, PASTED_VALUE)


def _sheet_parts(z: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name in upper case -> the zip entry of its XML."""
    book = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    targets: dict[str, str] = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        rid, where = re.search(r'\bId="([^"]+)"', rel), re.search(r'\bTarget="([^"]+)"', rel)
        if rid and where:
            targets[rid.group(1)] = where.group(1)
    out: dict[str, str] = {}
    for m in re.finditer(r'<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', book):
        part = targets[m.group(2)].lstrip("/")
        name = unescape(m.group(1), {"&quot;": '"', "&apos;": "'"}).upper()
        out[name] = part if part.startswith("xl/") else "xl/" + part
    return out


def _serial(d: datetime.datetime | datetime.date | datetime.time) -> float:
    """Excel's serial number for a date or a time (days since 30 December 1899, 1900 date system)."""
    if isinstance(d, datetime.time):
        return (d.hour * 3600 + d.minute * 60 + d.second + d.microsecond / 1e6) / 86400
    if not isinstance(d, datetime.datetime):
        d = datetime.datetime.combine(d, datetime.time())
    return (d.replace(tzinfo=None) - datetime.datetime(1899, 12, 30)).total_seconds() / 86400


def formula_at(path: Path, sheet: str, cell: str) -> str | None:
    """The formula stored in one cell, read from the file's XML (array formulas included)."""
    with zipfile.ZipFile(path) as z:
        xml = z.read(_sheet_parts(z)[sheet.upper()]).decode("utf-8")
    m = re.search(rf'<c r="{cell}"(?: [^>]*)?>(?:(?!</c>).)*?<f(?: [^>]*)?>(.*?)</f>', xml, re.S)
    return "=" + unescape(m.group(1)) if m else None


def plant(source: Path, target: Path, sheet: str, cell: str, new: object) -> None:
    """Copy ``source`` to ``target`` with one cell changed: a formula when ``new`` is a string starting with "=",
    otherwise a constant (a pasted value; a date is written as its serial number, as Excel pastes it). Only that
    cell's XML is rewritten, so a large workbook is not reloaded. The cached value is dropped: recalculate the copy
    before reading it."""
    with zipfile.ZipFile(source) as z:
        part = _sheet_parts(z)[sheet.upper()]
        xml = z.read(part).decode("utf-8")
        pattern = re.compile(rf'<c r="{cell}"((?: [^>]*?)?)(?:/>|>.*?</c>)', re.S)
        m = pattern.search(xml)
        if m is None:
            raise KeyError(f"{sheet}!{cell} is not in the file")
        attrs = re.sub(r' t="[^"]*"', "", m.group(1))
        array = re.search(r'<f( t="array"[^>]*)>', m.group(0))
        if isinstance(new, str) and new.startswith("="):
            fattrs = array.group(1) if array else ""
            cell_xml = f'<c r="{cell}"{attrs}><f{fattrs}>{escape(new[1:])}</f><v /></c>'
        elif isinstance(new, (datetime.datetime, datetime.date, datetime.time)):
            # a pasted date stays a date: its serial number, with the cell's own date format kept
            cell_xml = f'<c r="{cell}"{attrs} t="n"><v>{_serial(new)!r}</v></c>'
        elif isinstance(new, bool):
            cell_xml = f'<c r="{cell}"{attrs} t="b"><v>{int(new)}</v></c>'
        elif isinstance(new, (int, float)):
            cell_xml = f'<c r="{cell}"{attrs} t="n"><v>{new!r}</v></c>'
        elif new is None:
            cell_xml = f'<c r="{cell}"{attrs} />'
        else:
            cell_xml = f'<c r="{cell}"{attrs} t="inlineStr"><is><t>{escape(str(new))}</t></is></c>'
        xml = xml[:m.start()] + cell_xml + xml[m.end():]
        target.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as out:
            for info in z.infolist():
                out.writestr(info, xml.encode("utf-8") if info.filename == part else z.read(info.filename))
