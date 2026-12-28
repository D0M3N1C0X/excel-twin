// What a formula reads, when the answer is not in its text alone: excel_twin.follow in the page, the same rules.
//
// The rest of the workbook answers for what stands for a reference: a defined name, also one built on other names or
// on OFFSET; a table's column (Sales[Amount], [@Price]); a run of sheets (Jan:Mar!B3); and OFFSET and INDIRECT, worked
// out from the values last saved as far as a small calculator goes. When it does not go far enough the formula is
// reported as not followed to the end, never skipped in silence.

import { MAX_COL, MAX_ROW, area, cellOf, columnLetters, found, mask } from "./refs.js";

const W = "\\p{L}\\p{N}_";
const NAME_TEXT = `(?<![${W}.$'!\\\\\\]])(?:(?<sheet>'[^']*'|[\\p{L}_][${W}.]*)!)?(?<name>[\\p{L}_][${W}]*(?:\\.[${W}]+)*|\\\\[${W}.]*)(?![${W}.(!\\[])`;
// A defined name, or a table named whole: an identifier that is not a function call, a sheet or part of a reference.
export const NAME = new RegExp(NAME_TEXT, "gu");
const NAME_AT = new RegExp(NAME_TEXT, "uy");
const POINTER = new RegExp(`(?<![${W}.])(?:OFFSET|INDIRECT)\\s*\\(`, "giu");
// On masked text: a table's brackets, with the table's name when it is written, not another workbook's.
const TABLE = new RegExp(`(?<outside>!)?(?<name>[\\p{L}_][${W}.]*)?(?<bracket>\\[ *\\])(?![${W}.]*!)`, "gu");
const ITEM = /\[((?:[^[\]']|'.)*)\]|([^[\],:]+)|([,:])/gu;
const NUMBER_AT = /\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?/iy;
const NUMBER = /^(?:\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)$/i;
const TEXT_AT = /"((?:[^"]|"")*)"/y;
const CALL_AT = /([A-Z][A-Z0-9.]*)\s*\(/iy;
// What makes a name mean something else from one cell to the next: its own row or column.
const HERE = /\b(?:ROW|COLUMN)\s*\(\s*\)|@|#This Row/i;
const DEPTH = 12;                                // names built on names; a circle stops here

class Unknown extends Error {}                   // only a spreadsheet can say where this points
const unknown = () => { throw new Unknown("unknown"); };
const at = (re, text, i) => { re.lastIndex = i; return re.exec(text); };
const isArea = (v) => v !== null && typeof v === "object";
const areaKey = (a) => `${a.sheet}\t${a.col1}\t${a.row1}\t${a.col2}\t${a.row2}`;

// Follows the references of one workbook's formulas; what it learns about names and columns is kept.
// book: { sheetNames, values, names: Map(name -> text), tables } as readBook gives it.
export class Follower {
  constructor(book) {
    this.book = book;
    this.order = book.sheetNames.map((s) => s.toUpperCase());
    this.named = new Map(); this.columns = null; this.matches = new Map(); this.counts = new Map();
  }

  // Everything `formula`, written in cell "SHEET\tA1", reads: { areas, complete }.
  reads(formula, key, depth = 0) {
    const [sheet, ref] = key.split("\t"), cell = { sheet, ref };
    const out = { areas: [], complete: true }, add = (list) => { for (const a of list) out.areas.push(a); };
    for (const m of found(formula)) {
      const a = area(m, sheet);
      if (a && (m.sheet || !depth)) add(this.sheets(a));       // a name's reference with no sheet has no fixed place
    }
    const blank = mask(formula);
    if (blank.includes("[")) {
      for (const m of blank.matchAll(TABLE)) {
        if (m.groups.outside) continue;
        const end = m.index + m[0].length, start = end - m.groups.bracket.length;
        add(this.table(m.groups.name, formula.slice(start + 1, end - 1), cell));
      }
    }
    if (this.book.names.size || this.book.tables.size) {
      for (const m of blank.matchAll(NAME)) {
        const s = m.groups.sheet ? formula.slice(m.index, m.index + m.groups.sheet.length) : "";
        this.name(s, m.groups.name, cell, depth, out);
      }
    }
    for (const m of blank.matchAll(POINTER)) {
      try {
        const [target] = new Calculator(this, formula, cell, depth).atom(m.index);
        if (isArea(target)) add(this.sheets(target));
      } catch (e) {
        if (!(e instanceof Unknown) && !(e instanceof RangeError)) throw e;
        out.complete = false;
      }
    }
    return out;
  }

  sheets(a) {
    const i = a.sheet.indexOf(":");
    if (i < 0) return [a];
    const x = this.order.indexOf(a.sheet.slice(0, i)), y = this.order.indexOf(a.sheet.slice(i + 1));
    if (x < 0 || y < 0) return [];
    return this.order.slice(Math.min(x, y), Math.max(x, y) + 1).map((sheet) => ({ ...a, sheet }));
  }

  // The key in `names` of a name used in `cell`: the sheet's own first, then the workbook's.
  lookup(sheet, name, cell) {
    const own = sheet ? sheet.replace(/^'+|'+$/g, "").replaceAll("''", "'").toUpperCase() : cell.sheet, n = name.toUpperCase();
    return [`${own}!${n}`, n].find((k) => this.book.names.has(k)) ?? null;
  }

  name(sheet, name, cell, depth, out) {
    const key = this.lookup(sheet, name, cell);
    if (key === null) {
      const table = this.book.tables.get(name.toUpperCase());
      if (table && !sheet) out.areas.push(body(table));
      return;
    }
    if (depth >= DEPTH) return;
    const id = `${key}\t${cell.sheet}`;
    let known = this.named.get(id);
    if (!known) {
      const text = this.book.names.get(key);
      known = this.reads(`=${text}`, `${cell.sheet}\t${cell.ref}`, depth + 1);
      if (!HERE.test(text)) this.named.set(id, known);
    }
    for (const a of known.areas) out.areas.push(a);
    out.complete &&= known.complete;
  }

  table(name, inside, cell) {
    let table;
    if (name) table = this.book.tables.get(name.toUpperCase());
    else {                                       // [@Price] with no name: the table the cell is in
      const [c, r] = cellOf(cell.ref);
      table = [...this.book.tables.values()].find((t) => t.sheet === cell.sheet && t.col1 <= c && c <= t.col2 && t.row1 <= r && r <= t.row2);
    }
    return table ? structured(table, inside, cell) : [];
  }

  // ---- what the calculator asks about values
  column(sheet, col) {
    if (!this.columns) {
      this.columns = new Map();
      for (const [k, v] of this.book.values) {
        const i = k.indexOf("\t"), [c, r] = cellOf(k.slice(i + 1)), id = `${k.slice(0, i)}\t${c}`;
        const list = this.columns.get(id);
        if (list) list.push([r, v]); else this.columns.set(id, [[r, v]]);
      }
      for (const list of this.columns.values()) list.sort((a, b) => a[0] - b[0]);
    }
    return this.columns.get(`${sheet}\t${col}`) ?? [];
  }

  count(a, numbers) {
    const id = `${areaKey(a)}\t${numbers}`;
    let n = this.counts.get(id);
    if (n === undefined) {
      n = 0;
      for (let c = a.col1; c <= Math.min(a.col2, a.col1 + 200); c++) {
        for (const [r, v] of this.column(a.sheet, c)) if (a.row1 <= r && r <= a.row2 && (!numbers || typeof v === "number")) n += 1;
      }
      this.counts.set(id, n);
    }
    return n;
  }

  match(value, a) {
    const wanted = typeof value === "string" ? value.toUpperCase() : value;
    const id = `${areaKey(a)}\t${typeof wanted}\t${wanted}`;
    let n = this.matches.get(id);
    if (n === undefined) {
      const same = (v) => (typeof v === "string" ? v.toUpperCase() : v ?? null) === wanted;
      n = null;
      if (a.col1 === a.col2) {
        const hit = this.column(a.sheet, a.col1).find(([r, v]) => a.row1 <= r && r <= a.row2 && same(v));
        if (hit) n = hit[0] - a.row1 + 1;
      } else if (a.row1 === a.row2) {
        for (let c = a.col1; c <= a.col2 && n === null; c++) if (same(this.book.values.get(`${a.sheet}\t${columnLetters(c)}${a.row1}`))) n = c - a.col1 + 1;
      }
      this.matches.set(id, n);
    }
    return n ?? unknown();
  }
}

const body = (t) => ({ sheet: t.sheet, col1: t.col1, row1: Math.min(t.row1 + t.headers, t.row2), col2: t.col2, row2: Math.max(t.row2 - t.totals, t.row1) });

// The cells of Table[inside]: columns, one or a run of them, in the rows the # items name (the data rows when there is
// none; the cell's own row for @ and #This Row).
function structured(t, inside, cell) {
  const rows = [], names = [], b = body(t);
  let run = false;
  const item = (raw) => {
    const text = raw.replace(/'(.)/gu, "$1").trim().toUpperCase();
    if (text === "#ALL") rows.push([t.row1, t.row2]);
    else if (text === "#HEADERS") rows.push([t.row1, t.row1 + t.headers - 1]);
    else if (text === "#TOTALS") rows.push([t.row2 - t.totals + 1, t.row2]);
    else if (text === "#DATA") rows.push([b.row1, b.row2]);
    else if (text === "#THIS ROW") { const r = cellOf(cell.ref)[1]; rows.push([r, r]); }
    else if (text) names.push(text);
  };
  if (inside.startsWith("@")) { item("#This Row"); inside = inside.slice(1); }
  if (inside.includes("[")) {
    for (const m of inside.matchAll(ITEM)) {
      if (m[1] !== undefined) item(m[1]);
      else if (m[3] === ":") run = true;
      else if (m[2]?.trim()) item(m[2]);
    }
  } else item(inside);
  let spans = names.length ? names.map((n) => t.columns.indexOf(n)).filter((i) => i >= 0).map((i) => [i, i]) : [[0, t.col2 - t.col1]];
  if (run && spans.length === 2) spans = [[Math.min(spans[0][0], spans[1][0]), Math.max(spans[0][0], spans[1][0])]];
  return (rows.length ? rows : [[b.row1, b.row2]]).filter(([r1, r2]) => r1 <= r2)
    .flatMap(([r1, r2]) => spans.map(([c1, c2]) => ({ sheet: t.sheet, col1: t.col1 + c1, row1: r1, col2: t.col1 + c2, row2: r2 })));
}

// Just enough arithmetic to work out the arguments of OFFSET and INDIRECT from saved values. Every method takes a
// position in the text and gives back [value, position after it]; a value is a number, text, boolean, area or null.
class Calculator {
  constructor(follower, text, cell, depth) {
    this.f = follower; this.text = text; this.cell = cell; this.depth = depth;
    this.refs = new Map(found(text).map((m) => [m.start, m]));
  }

  skip(i) { while (i < this.text.length && " \n\r\t".includes(this.text[i])) i++; return i; }

  expression(i) {
    let [value, j] = this.sum(i);
    while (this.text[j] === "&") {
      const [other, k] = this.sum(j + 1);
      value = this.string(value) + this.string(other); j = k;
    }
    return [value, j];
  }

  binary(i, below, signs) {
    let [value, j] = below(i);
    while (j < this.text.length && signs.includes(this.text[j])) {
      const sign = this.text[j], [other, k] = below(j + 1), a = this.number(value), b = this.number(other);
      if (sign === "/" && b === 0) unknown();
      value = sign === "+" ? a + b : sign === "-" ? a - b : sign === "*" ? a * b : a / b; j = k;
    }
    return [value, j];
  }

  sum(i) { return this.binary(i, (k) => this.product(k), "+-"); }
  product(i) { return this.binary(i, (k) => this.signed(k), "*/"); }

  signed(i) {
    i = this.skip(i);
    if (this.text[i] === "-" || this.text[i] === "+") {
      const [value, j] = this.signed(i + 1);
      return [this.text[i] === "-" ? -this.number(value) : value, j];
    }
    return this.atom(i);
  }

  atom(i) {
    i = this.skip(i);
    let m;
    if (this.text[i] === "(") {
      const [value, j] = this.expression(i + 1);
      return this.text[j] === ")" ? [value, this.skip(j + 1)] : unknown();
    }
    if ((m = this.refs.get(i))) {
      const a = area(m, this.cell.sheet);
      if (!a || a.sheet.includes(":") || (this.depth && !m.sheet)) unknown();
      return [a, this.skip(m.end)];
    }
    if ((m = at(TEXT_AT, this.text, i))) return [m[1].replaceAll('""', '"'), this.skip(i + m[0].length)];
    if ((m = at(NUMBER_AT, this.text, i))) return [Number(m[0]), this.skip(i + m[0].length)];
    if ((m = at(CALL_AT, this.text, i))) {
      const [args, j] = this.arguments(i + m[0].length);
      return [this.call(m[1].toUpperCase(), args), this.skip(j)];
    }
    if ((m = at(NAME_AT, this.text, i))) return [this.named(m.groups.sheet ?? "", m.groups.name), this.skip(i + m[0].length)];
    return unknown();
  }

  // The arguments of a call, from after its "(" to after its ")"; one left empty is null.
  arguments(i) {
    const args = [];
    for (;;) {
      i = this.skip(i);
      let value = null;
      if (this.text[i] !== "," && this.text[i] !== ")") [value, i] = this.expression(i);
      args.push(value);
      if (this.text[i] === ")") return [args, i + 1];
      if (this.text[i] !== ",") unknown();
      i += 1;
    }
  }

  named(sheet, name) {
    if (!sheet && /^(?:TRUE|FALSE)$/i.test(name)) return name.toUpperCase() === "TRUE";
    const key = this.f.lookup(sheet, name, this.cell);
    if (key === null || this.depth >= DEPTH) unknown();
    const inner = new Calculator(this.f, this.f.book.names.get(key), this.cell, this.depth + 1);
    const [value, end] = inner.expression(0);
    return end === inner.text.length ? value : unknown();
  }

  call(name, args) {
    const first = args[0];
    if (name === "INDIRECT") {
      if (args.length > 1 && (args[1] === null || !this.number(args[1]))) unknown();      // R1C1 notation
      return this.address(this.string(first));
    }
    if ((name === "ROW" || name === "COLUMN") && first === null) return cellOf(this.cell.ref)[name === "ROW" ? 1 : 0];
    if (name === "MATCH") {
      if (args.length !== 3 || !isArea(args[1]) || (args[2] !== null && this.number(args[2]) !== 0)) unknown();
      return this.f.match(this.scalar(first), args[1]);
    }
    if (name === "COUNT" || name === "COUNTA") {
      if (!args.every(isArea)) unknown();
      return args.reduce((n, a) => n + this.f.count(a, name === "COUNT"), 0);
    }
    if (!isArea(first)) unknown();
    if (name === "ROW") return first.row1;
    if (name === "COLUMN") return first.col1;
    if (name === "ROWS") return first.row2 - first.row1 + 1;
    if (name === "COLUMNS") return first.col2 - first.col1 + 1;
    if (name === "OFFSET" && args.length >= 3 && args.length <= 5) return this.offset(first, args.slice(1));
    return unknown();
  }

  offset(base, [down, right, high = null, wide = null]) {
    const rows = Math.floor(this.number(down)), cols = Math.floor(this.number(right));
    const height = high === null ? base.row2 - base.row1 + 1 : Math.trunc(this.number(high));
    const width = wide === null ? base.col2 - base.col1 + 1 : Math.trunc(this.number(wide));
    if (!height || !width) unknown();
    const r = base.row1 + rows, c = base.col1 + cols;
    const r2 = r + height - Math.sign(height), c2 = c + width - Math.sign(width);
    const a = { sheet: base.sheet, col1: Math.min(c, c2), row1: Math.min(r, r2), col2: Math.max(c, c2), row2: Math.max(r, r2) };
    return a.row1 < 1 || a.col1 < 1 || a.row2 > MAX_ROW || a.col2 > MAX_COL ? unknown() : a;
  }

  address(raw) {
    const text = raw.trim(), [m] = found(text);
    if (m && m.start === 0 && m.end === text.length) {
      const a = area(m, this.cell.sheet);
      if (a) return a;
    }
    const whole = at(NAME_AT, text, 0);
    const value = whole && whole[0].length === text.length ? this.named("", text) : null;
    return isArea(value) ? value : unknown();
  }

  scalar(v) {
    if (!isArea(v)) return v;
    if (v.col1 !== v.col2 || v.row1 !== v.row2) unknown();
    return this.f.book.values.get(`${v.sheet}\t${columnLetters(v.col1)}${v.row1}`) ?? null;
  }

  number(v) {
    const x = this.scalar(v);
    if (x === null) return 0;
    if (typeof x === "number" || typeof x === "boolean") return Number(x);
    return NUMBER.test(x.trim()) ? Number(x) : unknown();
  }

  string(v) {
    const x = this.scalar(v);
    if (x === null) return "";
    if (typeof x === "boolean") return x ? "TRUE" : "FALSE";
    if (typeof x === "number") return String(Number(x.toPrecision(15)));
    return x.startsWith("#") ? unknown() : x;
  }
}
