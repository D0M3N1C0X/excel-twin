// References inside a formula's text: finding them, moving them, and writing them relative to the cell they are in.
// The same expressions and the same functions as excel_twin.refs in Python, checked against it in CI.
//
// A formula is read once, left to right, as a run of tokens: texts in quotes, references (with their sheet), and
// brackets. What is in quotes or in brackets is never a reference: Sales[Q1] is a column of a table, not the cell Q1.

export const MAX_ROW = 1048576, MAX_COL = 16384;

const W = "\\p{L}\\p{N}_";                       // what Python calls \w
const CELL = "\\$?[A-Z]{1,3}\\$?\\d+", COL = "\\$?[A-Z]{1,3}", ROW = "\\$?\\d+", SHEET = `[\\p{L}_][${W}.]*`;
// The look-arounds keep out function names (LOG10() and the exponent of a number (1E-9). The sheet may carry another
// workbook ([1]Data!B3) or be a run of sheets (Jan:Mar!B3).
const REFERENCE = `(?<![${W}.$'])(?:(?<sheet>'(?:[^']|'')+'|(?:\\[[^\\[\\]]*\\])?${SHEET}(?::${SHEET})?)!)?`
  + `(?<a>${CELL}|${COL}(?=:)|${ROW}(?=:\\$?\\d))(?::(?<b>${CELL}|${COL}|${ROW}))?(?![${W}(!])`;
const STRING = '"(?:[^"]|"")*"';
// Brackets, one level of nesting deep, as tables write them: Sales[[#Totals],[Q1]]. Inside, ' escapes a character.
const BRACKET = "\\[(?:[^\\[\\]']|'.|\\[(?:[^\\[\\]']|'.)*\\])*\\]";
const TOKEN = new RegExp(`(?<text>${STRING})|${REFERENCE}|(?<bracket>${BRACKET})`, "gu");
const OPAQUE = new RegExp(`${STRING}|'(?:[^']|'')+'(?=!)|${BRACKET}`, "gu");
const CORNER = /^(?:(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3})|(\$?)(\d+))$/;

const numbers = new Map(), letters = [""];
export function columnNumber(text) {
  let n = numbers.get(text);
  if (n === undefined) {
    n = 0;
    for (let i = 0; i < text.length; i++) n = n * 26 + text.charCodeAt(i) - 64;
    numbers.set(text, n);
  }
  return n;
}
export function columnLetters(n) {
  if (letters[n] !== undefined) return letters[n];
  let s = "";
  for (let k = n; k;) { const r = (k - 1) % 26; s = String.fromCharCode(65 + r) + s; k = (k - 1 - r) / 26; }
  if (n > 0 && n <= MAX_COL) letters[n] = s;
  return s;
}

// "C5" -> [column 3, row 5]. Read character by character: it runs for every cell of the workbook, more than once.
export function cellOf(ref) {
  let i = 0, col = 0;
  for (let c = ref.charCodeAt(0); c >= 65 && c <= 90; c = ref.charCodeAt(++i)) col = col * 26 + c - 64;
  return [col, Number(ref.slice(i))];
}

// The formula, letter for letter as long, with its texts, its quoted sheet names and what is in its brackets blanked.
export function mask(formula) {
  if (!/["'[]/.test(formula)) return formula;
  return formula.replace(OPAQUE, (m) => m[0] + " ".repeat(m.length - 2) + m[m.length - 1]);
}

// The references of a formula: [{ sheet, a, b, start, end }], sheet and b undefined when not written.
export function found(formula) {
  const out = [];
  for (const m of formula.matchAll(TOKEN)) {
    const { sheet, a, b } = m.groups;
    // half a range (B in "B:x", 3 in "3:4x") is not a reference
    if (a === undefined || (b === undefined && !/[A-Z]\$?\d/.test(a))) continue;
    out.push({ sheet, a, b, start: m.index, end: m.index + m[0].length });
  }
  return out;
}

const corners = new Map();
// [column or 0, whether a $ fixes it, row or 0, whether a $ fixes it]
function corner(ref) {
  let c = corners.get(ref);
  if (c === undefined) {
    const m = CORNER.exec(ref);
    c = m[2] ? [columnNumber(m[2]), !!m[1], Number(m[4]), !!m[3]] : m[6] ? [columnNumber(m[6]), !!m[5], 0, false] : [0, false, Number(m[8]), !!m[7]];
    if (corners.size > 200000) corners.clear();
    corners.set(ref, c);
  }
  return c;
}

function r1c1(ref, col, row) {
  const [c, fixedC, r, fixedR] = corner(ref);
  return (r ? (fixedR ? `R${r}` : `R[${r - row}]`) : "") + (c ? (fixedC ? `C${c}` : `C[${c - col}]`) : "");
}

// The formula in Excel's R1C1 notation: two cells hold the same copied formula exactly when this text is equal.
export function relativeFormula(formula, col, row) {
  let out = "", at = 0;
  for (const m of found(formula)) {
    out += formula.slice(at, m.start) + (m.sheet ? `${m.sheet.toUpperCase()}!` : "") + r1c1(m.a, col, row) + (m.b ? `:${r1c1(m.b, col, row)}` : "");
    at = m.end;
  }
  return out + formula.slice(at);
}

// A formula ready to be copied to other cells: Excel stores a block of copies once, and each copy is this one moved.
export class Shared {
  constructor(formula, cell) {
    [this.col, this.row] = cellOf(cell);
    this.pieces = []; this.corners = [];
    let at = 0;
    for (const m of found(formula)) {
      const a = m.start + (m.sheet ? m.sheet.length + 1 : 0);
      this.pieces.push(formula.slice(at, a)); this.corners.push(corner(m.a)); at = a + m.a.length;
      if (m.b) { this.pieces.push(":"); this.corners.push(corner(m.b)); at = m.end; }
    }
    this.last = formula.slice(at);
  }

  // The formula `cols` to the right and `rows` down; null when a reference would leave the sheet.
  moved(cols, rows) {
    let out = "";
    for (let i = 0; i < this.corners.length; i++) {
      let [c, fixedC, r, fixedR] = this.corners[i];
      out += this.pieces[i];
      if (c) {
        if (!fixedC && ((c += cols) < 1 || c > MAX_COL)) return null;
        out += (fixedC ? "$" : "") + columnLetters(c);
      }
      if (r) {
        if (!fixedR && ((r += rows) < 1 || r > MAX_ROW)) return null;
        out += (fixedR ? "$" : "") + r;
      }
    }
    return out + this.last;
  }

  // The copy in `cell`. A copy that would point outside the sheet is a lost reference.
  at(cell) { const [c, r] = cellOf(cell); return this.moved(c - this.col, r - this.row) ?? "=#REF!"; }
}

// The formula copied dRow down and dCol right, the way Excel fills it; null when a reference would leave the sheet.
export const shiftFormula = (formula, dRow, dCol) => new Shared(formula, "A1").moved(dCol, dRow);

// The rectangle one of `found` names, on `sheet` unless it names another; null when it is in another workbook. A run
// of sheets comes back as one sheet called "JAN:MAR".
export function area(m, sheet) {
  let target = sheet;
  if (m.sheet !== undefined) {
    if (m.sheet.includes("[")) return null;
    target = m.sheet[0] === "'" ? m.sheet.slice(1, -1).replaceAll("''", "'") : m.sheet;
  }
  target = target.toUpperCase();
  const [c1, , r1] = corner(m.a);
  if (m.b === undefined) return { sheet: target, col1: c1, row1: r1, col2: c1, row2: r1 };
  const [c2, , r2] = corner(m.b), a = c1 || 1, b = r1 || 1, c = c2 || MAX_COL, d = r2 || MAX_ROW;
  return { sheet: target, col1: Math.min(a, c), row1: Math.min(b, d), col2: Math.max(a, c), row2: Math.max(b, d) };
}

// The formula with every number taken out of its references, so =A5*$B$5 and =A6*$B$6 read the same.
export const formulaFamily = (formula) => formula.replace(TOKEN, (m, ...rest) => {
  const g = rest[rest.length - 1];
  return g.text !== undefined ? '""' : g.bracket !== undefined ? m : m.replace(/\d+/g, "#");
});
