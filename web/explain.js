// A guide to a workbook somebody else made, in plain words: excel_twin.explain in the page, the same rules and the
// same document, checked against it in CI.
//
//   explain(book, file)            the facts, with no language in them (book as readBook gives it)
//   guideDocument(facts, W, lang)  the guide as a list of headings, paragraphs and tables; W is words.json
//   guideBody(doc)                 as HTML; guideHtml(doc, W, lang) is a whole file to keep or send
//
// It is written by rule, from the formulas and the labels next to the cells: no AI, nothing sent anywhere.

import { split } from "./engine.js";
import { Follower } from "./follow.js";
import { MAX_ROW, area as areaOf, cellOf, columnLetters, found, relativeFormula } from "./refs.js";
import { fill, join, number, say, tree } from "./words.js";

const STEPS_PER_SHEET = 12, STEPS = 60, INPUTS = 25, RESULTS = 15;
const LONGEST = 240;                             // longer than this, the words are harder to read than the formula
const CHECKS = /RECONCIL|RICONCIL|CHECK|CONTROLL|VERIFIC|QUADRATUR/;
const GAP = 500;                                 // empty rows a column of data may have and still be one block
const LIST = 12;                                 // a column this short, with a name beside each cell, is listed cell by cell
const UP = 50, LEFT = 30, TOP = 20;              // how far a label is looked for
const NUMERIC = /^[0-9 .,%€$£+\-()/:]*$/;

const rect = (col1, row1, col2 = col1, row2 = row1) => ({ col1, row1, col2, row2 });
const size = (r) => (r.col2 - r.col1 + 1) * (r.row2 - r.row1 + 1);
const first = (r) => `${columnLetters(r.col1)}${r.row1}`, last = (r) => `${columnLetters(r.col2)}${r.row2}`;
const refOf = (r) => (size(r) === 1 ? first(r) : `${first(r)}:${last(r)}`);
const byPlace = (a, b) => a.row1 - b.row1 || a.col1 - b.col1;
const length = (s) => [...s].length;
const cut = (s, n) => [...s].slice(0, n).join("");
const push = (map, k, v) => { const list = map.get(k); if (list) list.push(v); else map.set(k, [v]); };

// [column, row] cells as rectangles: runs down each column, then columns next to each other with the same rows.
export function rectangles(cells, gap = 0) {
  const runs = new Map(), sorted = [...cells].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  let run = null;
  const close = () => { if (run) push(runs, `${run.row1}:${run.row2}`, run); };
  for (const [col, row] of sorted) {
    if (run && run.col1 === col && row - run.row2 <= gap + 1) run.row2 = row;
    else { close(); run = rect(col, row); }
  }
  close();
  const out = [];
  for (const same of runs.values()) {
    for (const r of same) {
      const o = out.at(-1);
      if (o && o.row1 === r.row1 && o.row2 === r.row2 && o.col2 === r.col1 - 1) o.col2 = r.col1; else out.push(r);
    }
  }
  return out.sort((a, b) => size(b) - size(a) || byPlace(a, b));
}

// A text on one line, cut when it is long.
function short(text) {
  const t = text.replace(/[^\S\ufeff]+/g, " ").replace(/^ | $/g, "");
  return length(t) <= 48 ? t : `${cut(t, 47).replace(/ $/, "")}…`;
}

// The texts next to the cells, which is all a workbook says about what its numbers are.
class Labels {
  constructor(book) { this.values = book.values; this.dates = book.dates; }
  value(sheet, col, row) { return this.values.get(`${sheet}\t${columnLetters(col)}${row}`); }

  text(sheet, col, row) {
    const v = this.value(sheet, col, row);
    if (typeof v !== "string" || v.startsWith("#") || this.dates.has(`${sheet}\t${columnLetters(col)}${row}`)) return "";
    const t = short(v);
    return NUMERIC.test(t) ? "" : t;
  }

  year(sheet, col, row) {
    const v = this.value(sheet, col, row);
    return Number.isInteger(v) && v >= 1990 && v <= 2100 && !this.dates.has(`${sheet}\t${columnLetters(col)}${row}`) ? String(v) : "";
  }

  // the nearest text above, or a year just above; else the first text at the top of the column
  head(sheet, col, row) {
    const year = row > 1 && this.year(sheet, col, row - 1);
    if (year) return year;
    for (let r = row - 1; r > Math.max(0, row - 1 - UP); r--) { const t = this.text(sheet, col, r); if (t) return t; }
    for (let r = 1; r <= Math.min(row, TOP); r++) { const t = this.text(sheet, col, r); if (t) return t; }
    return "";
  }

  // the nearest text to the left, and whether nothing stands between it and the cell
  side(sheet, col, row) {
    let near = true;
    for (let c = col - 1; c > Math.max(0, col - 1 - LEFT); c--) {
      const t = this.text(sheet, c, row);
      if (t) return [t, near];
      near &&= [undefined, null, ""].includes(this.value(sheet, c, row));
    }
    return ["", near];
  }

  // the cells of a short list of assumptions, each with its own name beside it; else the rectangle as it is
  oneByOne(sheet, r) {
    if (r.col1 !== r.col2 || size(r) < 2 || size(r) > LIST || this.heads(sheet, r)) return [r];
    const rows = [];
    for (let n = r.row1; n <= r.row2; n++) if (this.values.has(`${sheet}\t${columnLetters(r.col1)}${n}`)) rows.push(n);
    const names = rows.map((n) => this.side(sheet, r.col1, n)[0]);
    return names.every(Boolean) && new Set(names).size === names.length ? rows.map((n) => rect(r.col1, n)) : [r];
  }
  span(a, b) { return a && b && a !== b ? `${a} … ${b}` : a || b; }
  heads(sheet, r) { return this.span(this.head(sheet, r.col1, r.row1), this.head(sheet, r.col2, r.row1)); }

  // What a rectangle is called; "" when no text says. ownRow, ownColumn: it lies in those of the formula that reads it.
  of(sheet, r, ownRow = false, ownColumn = false) {
    if (r.col1 === r.col2 && r.row1 === r.row2) {
      const head = this.head(sheet, r.col1, r.row1), [side, near] = this.side(sheet, r.col1, r.row1);
      if (ownRow) return head || side;
      if (head && !near && head === this.text(sheet, r.col1, r.row1 - 1)) return head;
      return side && head && !near && !ownColumn ? `${side}, ${head}` : side || head;
    }
    if (r.row1 === r.row2 && !ownRow) return this.side(sheet, r.col1, r.row1)[0] || this.heads(sheet, r);
    const heads = this.heads(sheet, r);
    if (heads || ownRow) return heads;
    return this.span(this.side(sheet, r.col1, r.row1)[0], this.side(sheet, r.col1, Math.min(r.row2, MAX_ROW))[0]);
  }
}

const after = (list, x) => { let a = 0, b = list.length; while (a < b) { const m = (a + b) >> 1; if (list[m] <= x) a = m + 1; else b = m; } return a; };
const before = (list, x) => after(list, x - 1);  // whole numbers only

// Row intervals of one column with a weight each: how much weight touches a run of rows.
class Spans {
  constructor(spans) {
    const up = [...spans].sort((a, b) => a[0] - b[0]), down = [...spans].sort((a, b) => a[1] - b[1]);
    this.starts = up.map((s) => s[0]); this.ends = down.map((s) => s[1]);
    this.upTo = [0]; this.done = [0];
    for (const s of up) this.upTo.push(this.upTo.at(-1) + s[2]);
    for (const s of down) this.done.push(this.done.at(-1) + s[2]);
  }
  touching(row1, row2) { return this.upTo[after(this.starts, row2)] - this.done[before(this.ends, row1)]; }
}

// Who reads a cell: every area the formulas read, by column.
class Readers {
  constructor(columns) { this.columns = columns; this.raw = new Map(); this.spans = new Map(); }
  add(a, weight) {
    const cols = this.columns.get(a.sheet) ?? [];
    for (let i = before(cols, a.col1), end = after(cols, a.col2); i < end; i++) push(this.raw, `${a.sheet}\t${cols[i]}`, [a.row1, a.row2, weight]);
  }
  column(id) { if (!this.spans.has(id)) this.spans.set(id, new Spans(this.raw.get(id))); return this.spans.get(id); }
  touching(sheet, r) {
    let most = 0;
    for (let c = r.col1; c <= r.col2; c++) { const id = `${sheet}\t${c}`; if (this.raw.has(id)) most = Math.max(most, this.column(id).touching(r.row1, r.row2)); }
    return most;
  }
  unread(sheet, r) {
    let n = 0;
    for (let c = r.col1; c <= r.col2; c++) {
      const id = `${sheet}\t${c}`, spans = this.raw.has(id) ? this.column(id) : null;
      if (!spans?.touching(r.row1, r.row2)) { n += r.row2 - r.row1 + 1; continue; }
      for (let row = r.row1; row <= r.row2; row++) if (!spans.touching(row, row)) n += 1;
    }
    return n;
  }
}

// The cells of a sheet that hold the same copied formula: { sheet, rects (the largest first), cells }.
function groupsOf(book) {
  const form = new Map(), cells = new Map();
  for (const [k, f] of book.formulas) {
    const [sheet, ref] = split(k), at = cellOf(ref);
    const text = (f === "=#REF!" ? undefined : form.get(book.shared.get(k))) ?? relativeFormula(f, ...at);
    form.set(k, text);
    push(cells, `${sheet}\t${text}`, at);
  }
  return [...cells].map(([id, at]) => ({ sheet: id.slice(0, id.indexOf("\t")), rects: rectangles(at), cells: at.length }));
}

const union = (a, b) => ({ sheet: a.sheet, col1: Math.min(a.col1, b.col1), row1: Math.min(a.row1, b.row1), col2: Math.max(a.col2, b.col2), row2: Math.max(a.row2, b.row2) });
const inside = (a, b) => a.sheet === b.sheet && b.col1 <= a.col1 && a.col2 <= b.col2 && b.row1 <= a.row1 && a.row2 <= b.row2;
const touches = (a, sheet, r) => a.sheet === sheet && a.col1 <= r.col2 && r.col1 <= a.col2 && a.row1 <= r.row2 && r.row1 <= a.row2;
const areaId = (a) => `${a.sheet}\t${a.col1}\t${a.row1}\t${a.col2}\t${a.row2}`;
const unique = (list, id) => [...new Map(list.map((x) => [id(x), x])).values()];

// A number as a person would copy it: two decimals, four significant digits when it is smaller than one.
export function plain(v) {
  if (!Number.isFinite(v)) return "";
  if (v === 0) return "0";
  if (Math.abs(v) >= 1e15) return v.toExponential(2);
  const places = Math.abs(v) >= 1 ? 2 : Math.min(3 - Math.floor(Math.log10(Math.abs(v))), 12);
  const text = v.toFixed(places).replace(/(\.\d*?)0+$/, "$1").replace(/\.$/, "");
  return text === "-0" ? "0" : text;
}

function valueOf(v, date) {
  if (typeof v === "boolean") return ["bool", v ? "TRUE" : "FALSE"];
  if (date !== undefined) return date ? ["date", date] : ["none", ""];
  if (typeof v === "number") return ["num", plain(v)];
  const text = typeof v === "string" ? short(v) : "";
  return text ? ["text", text] : ["none", ""];
}

// How far one side of an area goes for each cell of the block: 0, 1, or null when it follows no such rule.
const moves = (a, b, steps) => (a === b ? 0 : b - a === steps ? 1 : null);
// The cells 0..steps of a block, along one direction, whose area touches lo..hi.
function run(a1, b1, a2, b2, steps, lo, hi) {
  const a = moves(a1, b1, steps), b = moves(a2, b2, steps);
  let start = 0, end = steps;
  if (a === null || b === null) return Math.min(a1, b1) <= hi && Math.max(a2, b2) >= lo ? [0, steps] : null;
  if (a) end = Math.min(end, hi - a1); else if (a1 > hi) return null;
  if (b) start = Math.max(start, lo - a2); else if (a2 < lo) return null;
  return start <= end ? [start, end] : null;
}
// How many cells a few rectangles cover together.
function covered(boxes) {
  if (boxes.length === 1) { const [[a, b], [c, d]] = boxes[0]; return (b - a + 1) * (d - c + 1); }
  const edges = (i) => [...new Set(boxes.flatMap((x) => [x[i][0], x[i][1] + 1]))].sort((a, b) => a - b);
  const xs = edges(0), ys = edges(1);
  let n = 0;
  for (let i = 0; i + 1 < xs.length; i++) for (let j = 0; j + 1 < ys.length; j++) {
    if (boxes.some(([[a, b], [c, d]]) => a <= xs[i] && xs[i] <= b && c <= ys[j] && ys[j] <= d)) n += (xs[i + 1] - xs[i]) * (ys[j + 1] - ys[j]);
  }
  return n;
}
// How many formulas read at least one cell of r.
function users(uses, r) {
  let n = 0;
  for (const [block, pairs] of uses) {
    const boxes = [];
    for (const [a, b] of pairs) {
      if (Math.min(a.col1, b.col1) > r.col2 || Math.max(a.col2, b.col2) < r.col1 || Math.min(a.row1, b.row1) > r.row2 || Math.max(a.row2, b.row2) < r.row1) continue;
      const x = run(a.col1, b.col1, a.col2, b.col2, block.col2 - block.col1, r.col1, r.col2);
      const y = run(a.row1, b.row1, a.row2, b.row2, block.row2 - block.row1, r.row1, r.row2);
      if (x && y) boxes.push([x, y]);
    }
    if (boxes.length) n += covered(boxes.slice(0, 20));
  }
  return n;
}

const EMPTY = (v) => v === undefined || v === null || v === "";

export function explain(book, file = "") {
  const titles = new Map(book.sheetNames.map((s) => [s.toUpperCase(), s]));
  const labels = new Labels(book), follower = new Follower(book), { values, formulas, dates } = book;
  const checks = new Set([...titles.keys()].filter((s) => CHECKS.test(s)));
  const isNumber = (k, v) => typeof v === "number" || dates.has(k);
  const groups = groupsOf(book);
  const counts = new Map([...titles.keys()].map((s) => [s, [0, 0, 0]]));       // formulas, numbers, texts
  const typed = new Map(), choices = new Map(), columns = new Map();
  const columnsOf = (s) => { if (!columns.has(s)) columns.set(s, new Set()); return columns.get(s); };
  for (const [k, v] of values) {
    if (EMPTY(v) || formulas.has(k)) continue;
    const [sheet, ref] = split(k), count = counts.get(sheet);
    if (!count) continue;
    const at = cellOf(ref);
    columnsOf(sheet).add(at[0]);
    if (isNumber(k, v)) { count[1] += 1; push(typed, sheet, at); } else count[2] += 1;
  }
  for (const g of groups) {
    counts.get(g.sheet)[0] += g.cells;
    const cols = columnsOf(g.sheet);
    for (const r of g.rects) for (let c = r.col1; c <= r.col2; c++) cols.add(c);
  }
  const sortedColumns = new Map([...columns].map(([s, c]) => [s, [...c].sort((a, b) => a - b)]));
  const readers = new Readers(sortedColumns), own = new Map(), links = new Map(), uses = new Map();
  let lost = 0, outside = 0;
  for (const g of groups) {
    const targets = new Set();
    let complete = true;
    for (const r of g.rects) {
      const a1 = `${g.sheet}\t${first(r)}`, a2 = `${g.sheet}\t${last(r)}`;
      const here = follower.reads(formulas.get(a1), a1);
      let areas = here.areas, pairs = areas.map((a) => [a, a]);
      complete &&= here.complete;
      if (a1 !== a2) {
        const there = follower.reads(formulas.get(a2), a2).areas;
        pairs = areas.length === there.length && areas.every((a, i) => a.sheet === there[i].sheet)
          ? areas.map((a, i) => [a, there[i]]) : [...areas, ...there].map((a) => [a, a]);
        areas = pairs.map(([a, b]) => union(a, b));
      }
      if (!checks.has(g.sheet)) {
        for (const s of new Set(areas.map((a) => a.sheet))) {
          push(uses, s, [r, unique(pairs.filter((p) => p[0].sheet === s), (p) => `${areaId(p[0])}\t${areaId(p[1])}`)]);
        }
      }
      const one = unique(areas, areaId);
      const kept = one.length <= 40 ? one.filter((a) => !one.some((b) => b !== a && inside(a, b))) : one;
      for (const a of kept) {
        targets.add(a.sheet);
        if (checks.has(g.sheet)) continue;
        const single = a.col1 === a.col2 && a.row1 === a.row2;
        if (g.cells > 1 && touches(a, g.sheet, r)) {             // a running series reads itself: not a reader
          if (!own.has(g)) own.set(g, new Readers(sortedColumns));
          own.get(g).add(a, size(r));
          if (single) continue;
        } else readers.add(a, size(r));
        if (single && counts.has(a.sheet)) {
          const k = `${a.sheet}\t${first(a)}`, v = values.get(k);
          const beside = a.sheet === g.sheet && ((r.col1 <= a.col1 && a.col1 <= r.col2) || (r.row1 <= a.row1 && a.row1 <= r.row2));
          if (!formulas.has(k) && !EMPTY(v) && !isNumber(k, v) && !beside) push(choices, a.sheet, [a.col1, a.row1]);
        }
      }
    }
    for (const s of targets) if (s !== g.sheet && counts.has(s)) { const id = `${g.sheet}\t${s}`; links.set(id, (links.get(id) ?? 0) + g.cells); }
    if (!complete) lost += g.cells;
    if (/\[\d+\]/.test(formulas.get(`${g.sheet}\t${first(g.rects[0])}`))) outside += g.cells;
  }
  const selves = [...own];
  const used = (sheet, r) => selves.slice(0, 200).reduce((n, [g, x]) => (g.sheet === sheet ? n + x.touching(sheet, r) : n), readers.touching(sheet, r));
  const filled = (r, sheet) => {
    let n = 0;
    for (let c = r.col1; c <= r.col2; c++) for (let row = r.row1; row <= r.row2; row++) if (!EMPTY(labels.value(sheet, c, row))) n += 1;
    return n;
  };
  // A column of data whose gaps were closed, opened again where a gap holds a formula or a text.
  const without = (r, sheet) => {
    if (size(r) === 1) return [r];
    const out = [];
    for (let c = r.col1; c <= r.col2; c++) {
      let start = 0, end = 0;
      for (let row = r.row1; row <= r.row2; row++) {
        const k = `${sheet}\t${columnLetters(c)}${row}`, v = values.get(k);
        if (formulas.has(k) || (!EMPTY(v) && !isNumber(k, v))) { if (start) out.push(rect(c, start, c, end)); start = 0; }
        else if (!EMPTY(v)) { start ||= row; end = row; }
      }
      if (start) out.push(rect(c, start, c, end));
    }
    const joined = [];
    for (const x of out.sort((a, b) => a.row1 - b.row1 || a.row2 - b.row2 || a.col1 - b.col1)) {
      const o = joined.at(-1);
      if (o && o.row1 === x.row1 && o.row2 === x.row2 && o.col2 === x.col1 - 1) o.col2 = x.col1; else joined.push(x);
    }
    return joined;
  };
  const value = (sheet, r) => { const k = `${sheet}\t${first(r)}`; return size(r) === 1 ? valueOf(values.get(k), dates.get(k)) : ["none", ""]; };

  // what is typed in
  const data = [];
  let idle = 0;
  for (const s of titles.keys()) {
    if (checks.has(s)) continue;
    const blocks = rectangles(typed.get(s) ?? [], GAP).flatMap((r) => without(r, s)).flatMap((r) => labels.oneByOne(s, r));
    for (const [c, r] of unique(choices.get(s) ?? [], String)) blocks.push(rect(c, r));
    for (const r of blocks) { const n = used(s, r); if (n) data.push([n, s, r]); else idle += filled(r, s); }
  }
  data.sort((a, b) => b[0] - a[0]);              // an upper bound; the exact count only for those it puts first
  const inputs = data.slice(0, 2 * INPUTS).map(([, s, r]) => ({ sheet: titles.get(s), cells: refOf(r), n: filled(r, s), label: labels.of(s, r),
    used: users(uses.get(s) ?? [], r), value: value(s, r) })).filter((x) => x.used).sort((a, b) => b.used - a.used);

  // the calculations, and those nobody reads
  const order = new Map([...titles.keys()].map((s, i) => [s, i]));
  const place = (g) => order.get(g.sheet);
  const shown = groups.filter((g) => !checks.has(g.sheet)).sort((a, b) => place(a) - place(b) || b.cells - a.cells || byPlace(a.rects[0], b.rects[0]));
  const steps = [], per = new Map(), leftOut = new Map(), ends = [];
  const others = selves.filter(([g]) => !checks.has(g.sheet)).slice(0, 200);
  for (const g of shown) {
    // read by nobody, or at most in half of its cells (the totals of twelve months, of which one goes on)
    const free = g.rects.slice(0, 50).find((r) => 2 * readers.unread(g.sheet, r) > size(r) && !others.some(([o, x]) => o !== g && x.touching(g.sheet, r)));
    if (free) ends.push([g, free]);
    if ((per.get(g.sheet) ?? 0) < STEPS_PER_SHEET && steps.length < STEPS) { per.set(g.sheet, (per.get(g.sheet) ?? 0) + 1); steps.push(g); }
    else leftOut.set(g.sheet, (leftOut.get(g.sheet) ?? 0) + 1);
  }
  const top = new Map(steps.map((g) => [g, [...g.rects].sort(byPlace)[0]]));
  steps.sort((a, b) => place(a) - place(b) || byPlace(top.get(a), top.get(b)));
  ends.sort((a, b) => Number(size(a[1]) > 1) - Number(size(b[1]) > 1) || size(a[1]) - size(b[1]) || place(b[0]) - place(a[0]) || byPlace(a[1], b[1]));

  const step = (g, block, whole = false) => {
    let r = block, aside = 0;
    if (whole && g.rects.length > 1) {           // a block with a few holes is told as one block
      const box = rect(Infinity, Infinity, 0, 0);
      for (const x of g.rects) {
        box.col1 = Math.min(box.col1, x.col1); box.row1 = Math.min(box.row1, x.row1);
        box.col2 = Math.max(box.col2, x.col2); box.row2 = Math.max(box.row2, x.row2);
      }
      if (5 * g.cells >= 4 * size(box) && g.rects.some((x) => x.col1 === box.col1 && x.row1 === box.row1)) { r = box; aside = size(box) - g.cells; }
    }
    const formula = formulas.get(`${g.sheet}\t${first(r)}`);
    let refs = [];
    const name = (m) => {
      const node = nameOf(m, formula, g.sheet, r, labels, titles), id = JSON.stringify(node);
      if (!refs.some((x) => JSON.stringify(x) === id)) refs.push(node);
      return node;
    };
    const said = tree(formula, name);
    if (said === null) { refs = []; for (const m of found(formula)) name(m); }
    return { sheet: titles.get(g.sheet), cells: refOf(r), aside, more: aside ? 0 : g.rects.length - 1, n: g.cells, label: labels.of(g.sheet, r),
      formula, tree: said, reads: refs.slice(0, 6), value: value(g.sheet, r) };
  };

  const pairs = [...links].map(([id, n]) => [...id.split("\t"), n]);
  const sheets = [...titles].map(([s, title]) => {
    const [f, n, t] = counts.get(s);
    const reads = pairs.filter((p) => p[0] === s).sort((a, b) => order.get(a[1]) - order.get(b[1])).map((p) => titles.get(p[1]));
    const readers_ = pairs.filter((p) => p[1] === s).sort((a, b) => order.get(a[0]) - order.get(b[0])).map((p) => p[0]);
    const role = checks.has(s) && f ? "checks" : !(f + n + t) ? "empty"
      : f ? (readers_.some((x) => !checks.has(x)) ? "calc" : reads.length ? "results" : "both")
        : !n && !readers_.length ? "notes" : readers_.length ? "data" : "apart";
    return { name: title, role, hidden: book.hidden.includes(title), formulas: f, numbers: n, texts: t, reads, readBy: readers_.map((x) => titles.get(x)), left: leftOut.get(s) ?? 0 };
  });
  return { file, formulas: formulas.size, distinct: groups.length, sheets,
    links: pairs.sort((a, b) => order.get(a[0]) - order.get(b[0]) || order.get(a[1]) - order.get(b[1])).map(([a, b, n]) => [titles.get(a), titles.get(b), n]),
    inputs: inputs.slice(0, INPUTS), inputsMore: Math.max(0, data.length - INPUTS),
    steps: steps.map((g) => step(g, g.rects[0], true)),
    results: ends.slice(0, RESULTS).map(([g, r]) => step(g, r)), resultsMore: Math.max(0, ends.length - RESULTS), idle, lost, outside };
}

// What a reference of the formula in the first cell of r stands for, over the whole block.
function nameOf(m, formula, sheet, r, labels, titles) {
  const written = formula.slice(m.start, m.end), text = written.slice(written.lastIndexOf("!") + 1).replaceAll("$", "");
  const a = areaOf(m, sheet);
  if (!a) return ["ref", "outside", text, ""];
  const other = a.sheet === sheet ? "" : titles.get(a.sheet) ?? a.sheet;
  if (a.sheet.includes(":") || (other && !titles.has(a.sheet))) return ["ref", "cells", text, other];
  const down = r.row2 - r.row1, across = r.col2 - r.col1;
  const shift = (corner) => {
    const [, fixedCol, col, fixedRow, row] = /^(\$?)([A-Z]*)(\$?)(\d*)$/.exec(corner);
    return [!col || fixedCol ? 0 : across, !row || fixedRow || (!col && fixedCol) ? 0 : down];
  };
  const [c1, r1] = shift(m.a), [c2, r2] = shift(m.b ?? m.a);
  const whole = rect(a.col1, a.row1, a.col2 + Math.max(c1, c2), Math.min(a.row2 + Math.max(r1, r2), MAX_ROW));
  if (!other) {
    const single = a.col1 === a.col2 && a.row1 === a.row2;
    if (single && down && r1 && a.col1 === r.col1 && (c1 || !across) && a.row1 === r.row1 - 1) return ["ref", "above", "", ""];
    if (single && across && c1 && a.row1 === r.row1 && (r1 || !down) && a.col1 === r.col1 - 1) return ["ref", "left", "", ""];
    if (across && c1 && a.col1 === a.col2 && a.col2 === r.col1 && a.row1 < a.row2 && a.row2 < r.row1 && r.row1 <= a.row2 + 2) return ["ref", "up", String(a.row2 - a.row1 + 1), ""];
  }
  const ownRow = !other && r.row1 <= a.row1 && a.row1 <= r.row2, ownColumn = !other && r.col1 <= a.col1 && a.col1 <= r.col2;
  const label = labels.of(a.sheet, whole, ownRow, ownColumn);
  if (label) {
    // a whole column read from inside its own rows: not the cell beside the formula, which has the same label
    const column = down && !r1 && !r2 && a.col1 === a.col2 && a.row1 <= r.row1 && r.row2 <= a.row2;
    return ["ref", column && !other ? "column" : "label", label, other];
  }
  if (down && r1 && ownRow && a.row1 === a.row2 && a.row1 === r.row1) {
    const x = columnLetters(a.col1), y = columnLetters(a.col2);
    return x === y ? ["ref", "row", x, ""] : ["ref", "rows", `${x}–${y}`, ""];
  }
  return ["ref", "cells", text, other];
}

// ---- in words

export function shown([kind, text], lang) {
  if (kind !== "num" || text.includes("e")) return kind === "num" ? number(text, lang) : text;
  const [whole, decimals = ""] = text.replace(/^-/, "").split("."), [comma, point] = lang === "it" ? [".", ","] : [",", "."];
  return (text[0] === "-" ? "−" : "") + whole.replace(/(?<=\d)(?=(\d{3})+$)/g, comma) + (decimals ? point + decimals : "");
}
const count = (n, lang) => shown(["num", String(n)], lang);
const plural = (t, k, n, lang) => fill(t[k][n === 1 ? 0 : 1], count(n, lang));

// What a calculation does; when it is too long to say, what it reads.
function sentence(s, W, lang) {
  if (s.tree !== null) {
    const text = say(s.tree, W, lang);
    if (length(text) <= LONGEST) { const c = cut(text, 1); return c.toUpperCase() + text.slice(c.length); }
  }
  const t = W[lang];
  if (!s.reads.length) return t.guide.long;
  return fill(t.guide.longReads, join(s.reads.map((x) => say(x, W, lang)), t.and));
}

export function guideDocument(g, W, lang = "en") {
  const t = W[lang].guide, many = g.sheets.length > 1, n = (k, x) => plural(t, k, x, lang);
  const where = (x) => (many ? `${x.sheet}, ` : "") + x.cells + (x.aside ? ` ${n("aside", x.aside)}` : x.more ? ` ${n("more", x.more)}` : "");
  const value = (x) => shown(x.value, lang) || (x.n === 1 ? "–" : n("cells", x.n));
  const label = (x) => x.label || t.unnamed;
  const out = [["title", fill(t.title, g.file)]];
  if (!g.formulas) out.push(["p", fill(t.noFormulas, n("sheets", g.sheets.length))]);
  else out.push(["p", fill(g.distinct < g.formulas ? t.intro : t.introAll, n("sheets", g.sheets.length), n("formulas", g.formulas), n("distinct", g.distinct))]);
  out.push(["h", t.sheetsTitle], ["table", t.sheetsHead, g.sheets.map((s) => [
    s.name + (s.hidden ? ` (${t.hidden})` : ""), t.roles[s.role],
    ["formulas", "numbers", "texts"].filter((k) => s[k]).map((k) => n(k, s[k])).join(", ") || "–", s.reads.join(", ") || "–"])]);
  if (g.links.length) out.push(["map", chart(g, t), t.mapNote]);
  if (g.inputs.length) {
    out.push(["h", t.inputsTitle], ["p", t.inputsNote], ["table", t.inputsHead,
      g.inputs.map((x) => [label(x), where(x), value(x), n("formulas", x.used)])]);
    if (g.inputsMore) out.push(["p", n("inputsMore", g.inputsMore)]);
  }
  if (g.steps.length) {
    out.push(["h", t.stepsTitle], ["p", t.stepsNote], ["table", t.stepsHead, g.steps.map((x) => [label(x), where(x), sentence(x, W, lang), ["code", x.formula]])]);
    const left = g.sheets.reduce((a, s) => a + s.left, 0);
    if (left) out.push(["p", n("stepsMore", left)]);
  }
  if (g.results.length) {
    out.push(["h", t.resultsTitle], ["p", t.resultsNote], ["table", t.resultsHead,
      g.results.map((x) => [label(x), where(x), value(x), sentence(x, W, lang)])]);
    if (g.resultsMore) out.push(["p", n("resultsMore", g.resultsMore)]);
  }
  const notes = g.formulas ? ["idle", "outside", "lost"].filter((k) => g[k]).map((k) => n(k, g[k])) : [];
  if (notes.length) out.push(["h", t.notesTitle], ["list", notes]);
  out.push(["small", t.how]);
  return out;
}

const escape = (s) => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;").replaceAll("'", "&#x27;");

// Which sheet reads which, as an SVG: data on the left, results on the right. At most 24 sheets are drawn.
function chart(g, t) {
  const linked = new Set(g.links.flatMap(([a, b]) => [a, b]));
  const names = g.sheets.map((s) => s.name).filter((n) => linked.has(n)).slice(0, 24), roles = new Map(g.sheets.map((s) => [s.name, s.role]));
  const links = g.links.filter(([a, b]) => names.includes(a) && names.includes(b));
  const both = new Set(links.map(([a, b]) => `${a}\t${b}`)), level = new Map(names.map((n) => [n, 0]));
  for (let i = 0; i < names.length; i++) {       // as many rounds as sheets: two that read each other stop there
    for (const [a, b] of links) if (level.get(a) <= level.get(b) && level.get(b) < names.length - 1 && !both.has(`${b}\t${a}`)) level.set(a, level.get(b) + 1);
  }
  const ranks = [...new Set(level.values())].sort((a, b) => a - b), columns = ranks.map((k) => names.filter((n) => level.get(n) === k));
  const tall = Math.max(0, ...columns.map((c) => c.length)), place = new Map();
  columns.forEach((column, x) => column.forEach((n, y) => place.set(n, [10 + x * 220, 10 + y * 56 + (tall - column.length) * 28])));
  const width = 20 + ranks.length * 220 - 60, height = 20 + tall * 56 - 16;
  let out = `<svg class="flow" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}" role="img" style="max-width:max(100%,${Math.floor(width * 3 / 4)}px);height:auto" aria-label="${escape(t.mapAlt)}" xmlns="http://www.w3.org/2000/svg">`;
  for (const [a, b] of links) {
    const [x2, y2] = place.get(a), [x1, y1] = place.get(b);
    out += x1 < x2 ? `<path class="link" d="M${x1 + 160} ${y1 + 20}C${x1 + 190} ${y1 + 20} ${x2 - 30} ${y2 + 20} ${x2} ${y2 + 20}"/>`
      : `<path class="link" d="M${x1 + 80} ${y1 + 20}L${x2 + 80} ${y2 + 20}"/>`;       // two sheets that read each other
  }
  for (const n of names) {
    const [x, y] = place.get(n), name = length(n) <= 19 ? n : `${cut(n, 18)}…`;
    out += `<g class="sheet is-${roles.get(n)}"><title>${escape(n)}</title><rect x="${x}" y="${y}" width="160" height="40" rx="8"/><text x="${x + 80}" y="${y + 25}" text-anchor="middle">${escape(name)}</text></g>`;
  }
  return `${out}</svg>`;
}

// The guide as HTML, without the page around it.
export function guideBody(doc, tags = { title: "h1", h: "h2", p: "p" }) {
  const cell = (c, head) => `<td data-h="${escape(head)}">${Array.isArray(c) ? `<code>${escape(c[1])}</code>` : escape(c)}</td>`;
  return doc.map(([kind, a, b]) => {
    if (kind === "map") return `<p>${escape(b)}</p>\n<div class="wide">${a}</div>`;
    if (kind === "table") {
      return `<div class="wide"><table><thead><tr>${a.map((h) => `<th scope="col">${escape(h)}</th>`).join("")}</tr></thead><tbody>${
        b.map((r) => `<tr>${r.map((c, i) => cell(c, a[i])).join("")}</tr>`).join("")}</tbody></table></div>`;
    }
    if (kind === "list") return `<ul>${a.map((x) => `<li>${escape(x)}</li>`).join("")}</ul>`;
    if (kind === "small") return `<p class="small">${escape(a)}</p>`;
    return `<${tags[kind]}>${escape(a)}</${tags[kind]}>`;
  }).join("\n");
}

// The guide as one file that opens anywhere, offline.
export const guideHtml = (doc, W, lang) => `<!DOCTYPE html>\n<html lang="${lang}">\n<head>\n<meta charset="utf-8">\n`
  + `<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>${escape(doc[0][1])}</title>\n`
  + `<style>${W.css}</style>\n</head>\n<body>\n<main>\n${guideBody(doc)}\n</main>\n</body>\n</html>\n`;
