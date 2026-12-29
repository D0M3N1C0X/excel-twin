"""
A formula in words: ``=ROUND(B5*C5,2)`` read as "(Hours × Rate), rounded to 2 decimals".

``tree`` turns a formula into nested lists, with every reference replaced by whatever ``name`` says it stands for;
``say`` turns that into a sentence in one of the languages of words.json. The functions people meet most have their own
wording there; the others keep their name and brackets. What the small grammar here does not cover (an array written in
place, two ranges side by side) gives None, and the guide then says which cells the formula reads instead of guessing.
web/words.js does the same from the same words.json.
"""
from __future__ import annotations

import json
import re
from collections.abc import Callable
from functools import cache
from importlib import resources
from typing import Any

from .refs import found, mask

Node = list[Any]

_SPACE = " \n\r\t"
_STRING = re.compile(r'"((?:[^"]|"")*)"')
_NUMBER = re.compile(r"\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?", re.I)
_CALL = re.compile(r"@?((?:_XLFN\.|_XLWS\.|_XLUDF\.)*)([^\W\d][\w.]*)\(", re.I)
_ERROR = re.compile(r"#(?:REF!|N/A|NAME\?|VALUE!|DIV/0!|NUM!|NULL!)")
_NAME = re.compile(r"@?(?:(?:'(?:[^']|'')+'|[^\W\d][\w.]*)!)?([^\W\d][\w.]*)?(\[)?")
_COMPARE = ("<=", ">=", "<>", "=", "<", ">")
_DEEP = 40


class _Unread(Exception):
    pass


@cache
def words() -> dict[str, Any]:
    out: dict[str, Any] = json.loads(resources.files("excel_twin").joinpath("words.json").read_text(encoding="utf-8"))
    return out


def tree(formula: str, name: Callable[[re.Match[str]], Node]) -> Node | None:
    """The formula as nested lists; ``name`` gives the node of each reference ``refs.found`` finds. None when the
    formula holds something the grammar does not know."""
    p = _Parser(formula, name)
    try:
        node, i = p.compare(1 if formula.startswith("=") else 0, 0)
    except (_Unread, IndexError):
        return None
    return node if i == len(formula) else None


class _Parser:
    def __init__(self, text: str, name: Callable[[re.Match[str]], Node]) -> None:
        self.text, self.blank, self.name = text, mask(text), name
        self.refs = {m.start(): m for m in found(text)}

    def skip(self, i: int) -> int:
        while i < len(self.text) and self.text[i] in _SPACE:
            i += 1
        return i

    def compare(self, i: int, deep: int) -> tuple[Node, int]:
        if deep > _DEEP:
            raise _Unread
        node, i = self.chain(i, deep, 0)
        while (sign := next((s for s in _COMPARE if self.text.startswith(s, i)), "")):
            other, i = self.chain(i + len(sign), deep, 0)
            node = ["op", sign, node, other]
        return node, i

    def chain(self, i: int, deep: int, level: int) -> tuple[Node, int]:
        if level == 4:
            return self.signed(i, deep)
        node, i = self.chain(i, deep, level + 1)
        while i < len(self.text) and self.text[i] in ("&", "+-", "*/", "^")[level]:
            sign = self.text[i]
            other, i = self.chain(i + 1, deep, level + 1)
            node = ["op", sign, node, other]
        return node, i

    def signed(self, i: int, deep: int) -> tuple[Node, int]:
        i = self.skip(i)
        sign = self.text[i]
        if sign in "+-":
            node, i = self.signed(i + 1, deep)
            return (["neg", node] if sign == "-" else node), i
        node, i = self.atom(i, deep)
        while i < len(self.text) and self.text[i] == "%":
            node, i = ["pct", node], self.skip(i + 1)
        return node, i

    def atom(self, i: int, deep: int) -> tuple[Node, int]:
        text = self.text
        if text[i] == "(":
            node, i = self.compare(i + 1, deep + 1)
            if text[i] != ")":
                raise _Unread
            return node, self.skip(i + 1)
        if (m := self.refs.get(i)) is not None:
            return self.name(m), self.end(m.end())
        if (m := _STRING.match(text, i)) is not None:
            return ["text", m[1].replace('""', '"')], self.end(m.end())
        if (m := _NUMBER.match(text, i)) is not None:
            return ["num", m[0]], self.end(m.end())
        if (m := _ERROR.match(text, i)) is not None:
            return ["name", m[0]], self.end(m.end())
        if (m := _CALL.match(text, i)) is not None:
            return self.call(m[2].upper(), m.end(), deep)
        m = _NAME.match(text, i)
        if m is None or m.end() == i:
            raise _Unread
        if m[2]:                                 # a table's column: Sales[Amount], [@Price]
            close = self.blank.index("]", m.end()) if "]" in self.blank[m.end():] else -1
            if close < 0:
                raise _Unread
            inside = text[m.end():close].lstrip("@")
            last = re.split(r"[\[\]]+", inside.strip("[]"))[-1]
            return ["name", re.sub(r"'(.)", r"\1", last).strip() or m[1] or inside], self.end(close + 1)
        if not m[1]:
            raise _Unread
        return ["name", m[1].replace("_", " ").strip() or m[1]], self.end(m.end())

    def end(self, i: int) -> int:
        """After a value: where the next sign is. Another value here would be an operator the grammar leaves out."""
        i = self.skip(i)
        if i < len(self.text) and self.text[i] not in "+-*/^&=<>,)%":
            raise _Unread
        return i

    def call(self, name: str, i: int, deep: int) -> tuple[Node, int]:
        args: list[Node] = []
        i = self.skip(i)
        if self.text[i] == ")":
            return ["call", name], self.end(i + 1)
        while True:
            i = self.skip(i)
            if self.text[i] in ",)":
                args.append(["none"])
            else:
                node, i = self.compare(i, deep + 1)
                args.append(node)
            if self.text[i] == ")":
                return ["call", name, *args], self.end(i + 1)
            if self.text[i] != ",":
                raise _Unread
            i += 1


def join(parts: list[str], last: str) -> str:
    """"a, b and c"."""
    return parts[0] if len(parts) == 1 else f"{', '.join(parts[:-1])} {last} {parts[-1]}"


def fill(template: str, *values: object) -> str:
    """The template with {1}, {2}... replaced, all at once: a value that holds a brace stays as it is."""
    return re.sub(r"\{(\d)\}", lambda m: str(values[int(m[1]) - 1]), template)


def number(text: str, lang: str) -> str:
    return text.replace(".", ",") if lang == "it" else text


def say(node: Node, lang: str = "en") -> str:
    """The tree in words."""
    text = _say(node, words()[lang], lang)
    return _contracted(text) if lang == "it" else text


_ARTICLES = {"il ": "l ", "lo ": "llo ", "la ": "lla ", "i ": "i ", "gli ": "gli ", "le ": "lle ", "l'": "ll'"}
_JOINED = re.compile(r"(?<!\w)(di|da|a|in) (il |lo |la |i |gli |le |l')")


def _contracted(text: str) -> str:
    """Italian joins a preposition to the article after it (di le -> delle); what is in quotes stays as it is."""
    stem = {"di": "de", "da": "da", "a": "a", "in": "ne"}
    return "".join(part if part[:1] in "“\"" else _JOINED.sub(lambda m: stem[m[1]] + _ARTICLES[m[2]], part)
                   for part in re.split(r"(“[^”]*”|\"[^\"]*\")", text))


def _operand(node: Node, w: dict[str, Any], lang: str) -> str:
    """A part of a larger expression: in brackets when it is itself made of several words."""
    text = _say(node, w, lang)
    plain = node[0] in ("ref", "num", "text", "name", "none") or (
        node[0] == "call" and node[1] not in w["calls"] and node[1] not in w["round"]
        and node[1] not in ("SUBTOTAL", "AND", "OR"))
    return text if plain else f"({text})"


def _say(node: Node, w: dict[str, Any], lang: str) -> str:
    kind = node[0]
    if kind == "ref":
        return place(node, w)
    if kind == "num":
        return number(node[1], lang)
    if kind == "text":
        return f'"{node[1]}"' if node[1] else str(w["empty"])
    if kind == "name":
        return str(node[1])
    if kind == "none":
        return str(w["nothing"])
    if kind == "neg":
        return f"−{_operand(node[1], w, lang)}"
    if kind == "pct":
        return f"{_operand(node[1], w, lang)}%"
    if kind == "op":
        sign, a, b = node[1:]
        if sign in w["compare"]:
            return f"{_operand(a, w, lang)} {w['compare'][sign]} {_operand(b, w, lang)}"
        # a chain of the same sign, or of + and −, needs no brackets on its left
        same = {"+": "+-", "-": "+-", "*": "*", "&": "&"}.get(sign, "")
        left = _say(a, w, lang) if a[0] == "op" and a[1] in same else _operand(a, w, lang)
        if sign in "+-" and a[0] == "op" and a[1] in "*/":
            left = _say(a, w, lang)
        right = _say(b, w, lang) if sign in "+-" and b[0] == "op" and b[1] in "*/" else _operand(b, w, lang)
        return f"{left} {w['signs'].get(sign, sign)} {right}"
    return _call(node[1], node[2:], w, lang)


def _call(name: str, args: list[Node], w: dict[str, Any], lang: str) -> str:
    said = [_say(a, w, lang) for a in args]
    n = len(args)
    if name in ("ROUND", "ROUNDUP", "ROUNDDOWN") and n == 2:
        digits = args[1][1] if args[1][0] == "num" else "0" if args[1][0] == "none" else ""
        if digits in ("0", "1", "2", "3", "4", "5", "6"):
            how = w["round"][name]
            return fill(how[min(int(digits), 2)], said[0], digits)
    if name == "SUBTOTAL" and n == 2 and args[0][0] == "num":
        known = {"9": "SUM", "109": "SUM", "1": "AVERAGE", "101": "AVERAGE", "3": "COUNTA", "103": "COUNTA",
                 "2": "COUNT", "102": "COUNT", "4": "MAX", "104": "MAX", "5": "MIN", "105": "MIN"}.get(args[0][1])
        if known:
            return _call(known, args[1:], w, lang)
    if name == "INDEX" and n in (2, 3) and args[1][0] == "call" and args[1][1] == "MATCH" and len(args[1]) >= 4 and (
            n == 2 or args[2][0] in ("num", "none")) and (key := _sought(args[1][2:], 2, w, lang)):
        return fill(w["lookup"], said[0], _say(args[1][3], w, lang), key)
    if name in ("AND", "OR") and n:
        parts = [f"({t})" if a[0] == "call" and a[1] in ("AND", "OR", "IF") else t
                 for a, t in zip(args, said, strict=True)]
        return join(parts, w["and" if name == "AND" else "or"])
    if name in ("SUMIFS", "AVERAGEIFS", "COUNTIFS", "MAXIFS", "MINIFS"):
        first = 0 if name == "COUNTIFS" else 1
        pairs = args[first:]
        if pairs and len(pairs) % 2 == 0:
            tests = join([_test(pairs[i], pairs[i + 1], w, lang) for i in range(0, len(pairs), 2)], w["and"])
            return fill(w["calls"][name], said[0], tests)
    if name in ("SUMIF", "AVERAGEIF", "COUNTIF") and n >= 2:
        return fill(w["calls"][name], said[2] if n > 2 else said[0], _test(args[0], args[1], w, lang))
    last = {"VLOOKUP": 3, "HLOOKUP": 3, "MATCH": 2}.get(name)
    if last and n >= last:
        if not (key := _sought(args, last, w, lang)):
            return _plain(name, args, said)
        said[0] = key
    if name == "IF":                             # an IF as the condition or the first answer; as the last, it reads on
        said = [f"({t})" if i < 2 and a[:2] == ["call", "IF"] else t
                for i, (a, t) in enumerate(zip(args, said, strict=True))]
    how = w["calls"].get(name)
    if isinstance(how, str) and "{*}" in how and n:
        return how.replace("{*}", join(said, w["and"]))
    if isinstance(how, dict) and str(n) in how:
        return fill(how[str(n)], *said)
    if n == 0 and name in w["alone"]:
        return str(w["alone"][name])
    return _plain(name, args, said)


def _plain(name: str, args: list[Node], said: list[str]) -> str:
    return f"{name}({'; '.join('' if a[0] == 'none' else s for a, s in zip(args, said, strict=True))})"


def _sought(args: list[Node], mode: int, w: dict[str, Any], lang: str) -> str:
    """What a lookup looks for: the value itself, or the nearest one when the last argument is TRUE, 1, -1 or missing;
    "" when only the file knows, because that argument is itself computed."""
    key, how = _say(args[0], w, lang), args[mode] if len(args) > mode else ["num", "1"]
    if how in (["num", "0"], ["name", "FALSE"], ["call", "FALSE"], ["none"]):
        return key
    if how in (["num", "1"], ["name", "TRUE"], ["call", "TRUE"]):
        return fill(w["near"][0], key)
    return fill(w["near"][1], key) if how == ["neg", ["num", "1"]] else ""


def _test(where: Node, what: Node, w: dict[str, Any], lang: str) -> str:
    """One condition of SUMIF and the like: the range, and the value or the comparison written as text (">5")."""
    left = _say(where, w, lang)
    sign, rest = "=", what
    if what[0] == "text":
        sign = next((s for s in _COMPARE if what[1].startswith(s)), "")
        rest = ["text", what[1][len(sign):]]
        sign = sign or "="
        if _NUMBER.fullmatch(rest[1]):
            rest = ["num", rest[1]]
    elif what[0] == "op" and what[1] == "&" and what[2][0] == "text" and what[2][1] in _COMPARE:
        sign, rest = what[2][1], what[3]
    return f"{left} {w['compare'][sign]} {_operand(rest, w, lang)}"


def place(node: Node, w: dict[str, Any]) -> str:
    """A reference: ["ref", how, text, sheet]. ``how`` is a label found on the sheet, plain cells, or a position."""
    _, how, text, sheet = node
    out = fill(w["places"][how], text) if how in w["places"] else str(text)
    return fill(w["of"], out, sheet) if sheet else out
