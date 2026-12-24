// excel-twin in the browser: the same check and the same coverage as the Python package, on a workbook the user
// opens in this page. Nothing here touches the page or the network, so tests/js/check_engine.mjs runs it in Node
// against vectors written by Python (tests/js_vectors.py): the page and the library cannot drift apart.
//
// Cells are keyed "SHEET NAME IN UPPER CASE\tA1", like the (sheet, ref) tuples of excel_twin.evaluate.

export const ERRORS = ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "Err:"];
export const key = (sheet, ref) => `${sheet.toUpperCase()}\t${ref}`;
export const split = (k) => { const i = k.indexOf("\t"); return [k.slice(0, i), k.slice(i + 1)]; };

export const DEFAULT_LAYOUT = Object.freeze({
  sheet: "Reconciliation", firstRow: 7, areaCol: "A", itemCol: "B", pythonCol: "D", workbookCol: "E",
  matchCol: "G", summaryCell: "B3", yes: "Yes",
});

// ---- Excel's ROUND (excel_twin.evaluate.excel_round) ---------------------------------------------------
// Cut to 15 significant digits, then round half away from zero in decimal, not in binary.
export function excelRound(x, d) {
  if (!Number.isFinite(x)) return x;
  const s = Number(x).toPrecision(15);
  const neg = s.startsWith("-");
  let [mant, exp] = (neg ? s.slice(1) : s).split("e");
  exp = Number(exp || 0);
  let [ip, fp = ""] = mant.split(".");
  let digits = ip + fp;
  let point = ip.length + exp;                              // digits before the decimal point
  if (point < 0) { digits = "0".repeat(-point) + digits; point = 0; }
  const lead = digits.search(/[1-9]/);
  if (lead < 0) return x;                                   // zero
  if (point - 1 - lead + d >= 28) return x;                 // as the Python version: nothing left to round
  const keep = point + d;
  if (keep < 0) return 0;
  if (digits.length <= keep) return x;
  const head = digits.slice(0, keep) || "0";
  let n = BigInt(head);
  if (Number(digits[keep]) >= 5) n += 1n;
  const r = Number(`${n}e${-d}`);
  return neg ? -r : r;
}
// What a pure binary round gives on the same input: the bug excel-twin corrects in `formulas`.
export const naiveRound = (x, d) => Math.round(x * 10 ** d) / 10 ** d;

// ---- the check (excel_twin.reconcile) ------------------------------------------------------------------
const isNumber = (v) => typeof v === "number";

export function labelledRows(values, layout = DEFAULT_LAYOUT) {
  const s = layout.sheet.toUpperCase(), col = layout.itemCol;
  const rows = new Set();
  for (const k of values.keys()) {
    const [sheet, ref] = split(k);
    if (sheet !== s || !ref.startsWith(col)) continue;
    const rest = ref.slice(col.length);
    if (/^\d+$/.test(rest) && Number(rest) >= layout.firstRow) rows.add(Number(rest));
  }
  return [...rows].sort((a, b) => a - b);
}

export function check(values, layout = DEFAULT_LAYOUT, nChecks = null) {
  const s = layout.sheet.toUpperCase();
  const get = (ref) => values.get(`${s}\t${ref}`) ?? null;
  const rows = nChecks == null ? labelledRows(values, layout)
    : Array.from({ length: nChecks }, (_, i) => layout.firstRow + i);
  const formulaErrors = [];
  for (const [k, v] of values) {
    if (!isNumber(v) && typeof v !== "boolean" && ERRORS.some((e) => String(v).startsWith(e))) {
      const [sheet, ref] = split(k);
      formulaErrors.push({ sheet, ref, value: v });
    }
  }
  const lines = rows.map((row) => ({
    row, area: get(`${layout.areaCol}${row}`), item: get(`${layout.itemCol}${row}`),
    python: get(`${layout.pythonCol}${row}`), workbook: get(`${layout.workbookCol}${row}`),
    match: get(`${layout.matchCol}${row}`) === layout.yes,
  }));
  const mismatches = lines.filter((l) => !l.match);
  return {
    checks: rows.length, formulaErrors, mismatches, lines, summary: get(layout.summaryCell),
    ok: rows.length > 0 && formulaErrors.length === 0 && mismatches.length === 0,
  };
}

// Which sheet is the Reconciliation sheet, and which word means a match, when the user did not say.
const NAMES = /^(reconciliation|riconciliazione|conciliaci[oó]n|abgleich|rapprochement|uzgodnienie)$/i;
const WORDS = ["Yes", "Sì", "Si", "Ja", "Oui", "Sí", "Tak", "TRUE"];
export function detectLayout(values, sheetNames) {
  const sheet = sheetNames.find((n) => NAMES.test(n.trim()))
    ?? sheetNames.find((n) => /reconc|riconc|concil/i.test(n));
  if (!sheet) return null;
  const layout = { ...DEFAULT_LAYOUT, sheet };
  const s = sheet.toUpperCase();
  const at = (ref) => values.get(`${s}\t${ref}`);
  // the item column is B, or C when the header row names C as the item and B as something else (the pay
  // transparency kit has Area, Employer, Item)
  const header = (col) => String(at(`${col}${layout.firstRow - 1}`) ?? "");
  if (!/item|voce|label|figure/i.test(header("B")) && /item|voce|label|figure/i.test(header("C"))) layout.itemCol = "C";
  const counts = new Map();
  for (let r = layout.firstRow; r < layout.firstRow + 5000; r++) {
    const v = at(`${layout.matchCol}${r}`);
    if (v == null) continue;
    const w = String(v);
    if (WORDS.includes(w)) counts.set(w, (counts.get(w) || 0) + 1);
  }
  if (counts.size) layout.yes = [...counts].sort((a, b) => b[1] - a[1])[0][0];
  return layout;
}

// ---- references and coverage (excel_twin.coverage) ------------------------------------------------------
// The same expression as coverage.REFERENCE in Python.
const REFERENCE = /(?<![\p{L}\p{N}_.$'])(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}(?=:)|\$?\d+(?=:\$?\d))(?::(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}|\$?\d+))?(?![\p{L}\p{N}_(!])/gu;
const STRING = /"(?:[^"]|"")*"/g;
// A defined name: the same expression as coverage.NAME in Python.
const NAME = /(?<![\p{L}\p{N}_.$'!\\])([\p{L}_][\p{L}\p{N}_]*(?:\.[\p{L}\p{N}_]+)*|\\[\p{L}\p{N}_.]*)(?![\p{L}\p{N}_.(!\[])/gu;
export const MAX_ROW = 1048576, MAX_COL = 16384;

export function columnNumber(letters) { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
export function columnLetters(n) { let s = ""; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; }
function corner(ref, whole, wholeCol = 1) {
  if (/^\$?\d+$/.test(ref)) return [wholeCol, Number(ref.replace("$", ""))];
  const m = /^\$?([A-Z]{1,3})\$?(\d*)$/.exec(ref);
  return [columnNumber(m[1]), m[2] ? Number(m[2]) : whole];
}

// names: Map "NAME" or "SHEET!NAME" (upper case) -> [area, ...], as readBook gives it; optional.
export function references(formula, sheet, names = null) {
  const text = formula.replace(STRING, '""');
  const out = [];
  if (names && names.size) {
    for (const m of text.matchAll(NAME)) {
      const n = m[1].toUpperCase();
      const areas = names.get(`${sheet.toUpperCase()}!${n}`) ?? names.get(n);
      if (areas) out.push(...areas);
    }
  }
  for (const m of text.matchAll(REFERENCE)) {
    const [whole, name, a, b0] = m;
    const b = b0 ?? a;
    if (!whole.includes(":") && !/\d/.test(a)) continue;
    const target = name == null ? sheet : name.startsWith("'") ? name.slice(1, -1).replaceAll("''", "'") : name;
    const [c1, r1] = corner(a, 1), [c2, r2] = corner(b, MAX_ROW, MAX_COL);
    out.push({ sheet: target.toUpperCase(), col1: Math.min(c1, c2), row1: Math.min(r1, r2), col2: Math.max(c1, c2), row2: Math.max(r1, r2) });
  }
  return out;
}

function lowerBound(a, x) { let lo = 0, hi = a.length; while (lo < hi) { const m = (lo + hi) >> 1; if (a[m] < x) lo = m + 1; else hi = m; } return lo; }
function upperBound(a, x) { let lo = 0, hi = a.length; while (lo < hi) { const m = (lo + hi) >> 1; if (a[m] <= x) lo = m + 1; else hi = m; } return lo; }

// formulas: Map key -> "=..." ; returns { formulas, covered: Set of keys, bySheet: [[sheet, covered, total], ...] }
export function coverage(formulas, layout = DEFAULT_LAYOUT, names = null) {
  const rec = layout.sheet.toUpperCase(), col = layout.workbookCol;
  const rows = [], model = [];
  for (const k of formulas.keys()) {
    const [sheet, ref] = split(k);
    if (sheet === rec) {
      const rest = ref.startsWith(col) ? ref.slice(col.length) : "";
      if (/^\d+$/.test(rest) && Number(rest) >= layout.firstRow) rows.push(Number(rest));
    } else model.push(k);
  }
  rows.sort((a, b) => a - b);
  const cols = new Map(), bySheetCols = new Map();
  for (const k of model) {
    const [sheet, ref] = split(k);
    const [c, r] = corner(ref, 0);
    const ck = `${sheet}\t${c}`;
    if (!cols.has(ck)) { cols.set(ck, []); if (!bySheetCols.has(sheet)) bySheetCols.set(sheet, []); bySheetCols.get(sheet).push(c); }
    cols.get(ck).push(r);
  }
  for (const v of cols.values()) v.sort((a, b) => a - b);
  const seen = new Set(), queue = [];
  const visit = (formula, sheet) => {
    for (const area of references(formula, sheet, names)) {
      for (const c of bySheetCols.get(area.sheet) ?? []) {
        if (c < area.col1 || c > area.col2) continue;
        const rs = cols.get(`${area.sheet}\t${c}`), letters = columnLetters(c);
        for (let i = lowerBound(rs, area.row1), end = upperBound(rs, area.row2); i < end; i++) {
          const k = `${area.sheet}\t${letters}${rs[i]}`;
          if (!seen.has(k)) { seen.add(k); queue.push(k); }
        }
      }
    }
  };
  for (const row of rows) { const f = formulas.get(`${rec}\t${col}${row}`); if (f != null) visit(f, rec); }
  for (let i = 0; i < queue.length; i++) visit(formulas.get(queue[i]), split(queue[i])[0]);
  const bySheet = new Map();
  for (const k of model) {
    const sheet = split(k)[0];
    const [c, n] = bySheet.get(sheet) ?? [0, 0];
    bySheet.set(sheet, [c + (seen.has(k) ? 1 : 0), n + 1]);
  }
  return { formulas: model.length, covered: seen, bySheet: [...bySheet].map(([s, [c, n]]) => [s, c, n]),
    get share() { return model.length ? seen.size / model.length : 0; } };
}

// ---- shared formulas: Excel writes a block of copied formulas once, the others point at it ---------------
// Shift every relative reference of the master by the follower's offset, the way Excel fills a formula down.
export function shiftFormula(formula, dRow, dCol) {
  const parts = formula.split(/("(?:[^"]|"")*")/);
  return parts.map((p, i) => (i % 2 ? p : p.replace(REFERENCE, (whole, name, a, b) => {
    const move = (ref) => /^\d+$/.test(ref) ? String(Number(ref) + dRow) : ref.replace(/^(\$?)([A-Z]{1,3})(\$?)(\d*)$/, (_, dc, letters, dr, row) =>
      dc + (dc ? letters : columnLetters(columnNumber(letters) + dCol)) + dr + (row === "" ? "" : dr ? row : String(Number(row) + dRow)));
    return (name != null ? `${name}!` : "") + move(a) + (b != null ? `:${move(b)}` : "");
  }))).join("");
}

// ---- two versions of a workbook (excel_twin.diff) -----------------------------------------------------------
export const DIFF_KINDS = ["pasted", "overwritten", "cleared", "changed", "added", "inputs"];
export const LOST = ["pasted", "overwritten", "cleared"];

// A book from readBook -> Map key -> { formula, value, shown }, as diff.read gives it.
export function cellsOf(book) {
  const out = new Map();
  for (const [k, f] of book.formulas) out.set(k, { formula: f, value: null, shown: book.values.get(k) ?? null });
  for (const [k, v] of book.values) if (!book.formulas.has(k)) out.set(k, { formula: null, value: v, shown: null });
  return out;
}

function sameValue(a, b) {
  if (typeof a === "boolean" || typeof b === "boolean") return a === b;
  if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= Math.max(1e-12 * Math.max(Math.abs(a), Math.abs(b)), 1e-12);
  return a === b;
}

function diffKind(a, b) {
  if (a && a.formula != null) {
    if (!b) return "cleared";
    if (b.formula == null) return a.shown != null && sameValue(a.shown, b.value) ? "pasted" : "overwritten";
    return a.formula !== b.formula ? "changed" : null;
  }
  if (b && b.formula != null) return "added";
  if (!a || !b) return "inputs";
  return sameValue(a.value, b.value) ? null : "inputs";
}

// old, now: books from readBook. Returns { changes: [{ kind, sheet, cell, before, after }], sheetsAdded,
// sheetsRemoved, counts, lost, ok }, changes in sheet, row, column order.
export function diffBooks(old, now) {
  const a = cellsOf(old), b = cellsOf(now);
  const sheetsOf = (m) => new Set([...m.keys()].map((k) => split(k)[0]));
  const sa = sheetsOf(a), sb = sheetsOf(b);
  const sheetsAdded = [...sb].filter((s) => !sa.has(s)).sort(), sheetsRemoved = [...sa].filter((s) => !sb.has(s)).sort();
  const text = (c) => (c == null ? "(empty)" : c.formula != null ? c.formula : typeof c.value === "string" ? `'${c.value}'` : String(c.value));
  const order = (k) => { const [s, ref] = split(k); const m = /^([A-Z]+)(\d+)$/.exec(ref); return [s, Number(m[2]), columnNumber(m[1])]; };
  const keys = [...new Set([...a.keys(), ...b.keys()])].map((k) => [k, order(k)])
    .sort((x, y) => (x[1][0] < y[1][0] ? -1 : x[1][0] > y[1][0] ? 1 : x[1][1] - y[1][1] || x[1][2] - y[1][2]));
  // a deleted sheet loses its formulas, unless a sheet that was added holds all of them in the same cells (renamed)
  const formulasOf = (m, s) => new Map([...m].filter(([k, c]) => c.formula != null && split(k)[0] === s).map(([k, c]) => [split(k)[1], c.formula]));
  const arrived = sheetsAdded.map((s) => formulasOf(b, s));
  const renamed = new Set(sheetsRemoved.filter((s) => {
    const f = [...formulasOf(a, s)];
    return arrived.some((n) => f.every(([ref, text]) => n.get(ref) === text));
  }));
  const changes = [];
  for (const [k] of keys) {
    const [sheet, cell] = split(k);
    if (sheetsAdded.includes(sheet) || renamed.has(sheet)) continue;
    if (sheetsRemoved.includes(sheet) && a.get(k)?.formula == null) continue;
    const kind = diffKind(a.get(k), b.get(k));
    if (kind) changes.push({ kind, sheet, cell, before: text(a.get(k)), after: text(b.get(k)) });
  }
  const counts = Object.fromEntries(DIFF_KINDS.map((x) => [x, changes.filter((c) => c.kind === x).length]));
  const lost = changes.filter((c) => LOST.includes(c.kind));
  return { changes, sheetsAdded, sheetsRemoved, counts, lost, ok: lost.length === 0 };
}

// ---- mistakes a workbook shows by itself (excel_twin.lint) ------------------------------------------------
// The same rules as the Python module, checked in CI against it (tests/js_vectors.py).
export const LINT_KINDS = ["inconsistent", "pasted", "short_total", "error", "hardcoded"];
export const MISTAKES = ["inconsistent", "pasted", "short_total", "error"];
const PART = /(\$?)([A-Z]{1,3})(\$?)(\d+)|(\$?)([A-Z]{1,3})|(\$?)(\d+)/g;
const SHEET_QUOTED = /'(?:[^']|'')+'!/g;
const CALENDAR = /\b(?:DATE|TIME)\s*\([^()]*\)/gi;
const NUMBER = /(?<![\p{L}\p{N}_.$:!\]])(\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)(%?)(?![\p{L}\p{N}_.(:!\[])/giu;
const PLAIN = new Set([100, 1000, 7, 24, 52, 60, 360, 365, 3600]);
const SUMS = /^=\s*(?:SUM|SUBTOTAL\(\s*(?:9|109)\s*,)\s*\(?\s*(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)\s*\)\s*$/i;
const SUBTOTAL = /^=\s*(?:SUM|SUBTOTAL|AVERAGE|MIN|MAX|COUNT|COUNTA)\s*\(/i;
const NEXT = ["above", "to the left"];
const cellOf = (ref) => { const m = /^([A-Z]{1,3})(\d+)$/.exec(ref); return [columnNumber(m[1]), Number(m[2])]; };

// lint.relative: the formula in R1C1 notation, so two cells hold the same copied formula when the text is equal.
export function relativeFormula(formula, col, row) {
  const strings = [];
  const text = formula.replace(STRING, (s) => { strings.push(s); return `"${strings.length - 1}"`; });
  const part = (_, d1, c, d2, r, d3, c2, d4, r2) => {
    if (c) return `R${d2 ? r : `[${Number(r) - row}]`}C${d1 ? columnNumber(c) : `[${columnNumber(c) - col}]`}`;
    if (c2) return `C${d3 ? columnNumber(c2) : `[${columnNumber(c2) - col}]`}`;
    return `R${d4 ? r2 : `[${Number(r2) - row}]`}`;
  };
  const out = text.replace(REFERENCE, (whole, name, a) => {
    if (!whole.includes(":") && !/\d/.test(a)) return whole;
    const head = name == null ? "" : `${name}!`;
    return head.toUpperCase() + whole.slice(head.length).replace(PART, part);
  });
  return out.replace(/"(\d+)"/g, (_, i) => strings[Number(i)]);
}

export function formulaFamily(formula) {
  return formula.replace(STRING, '""').replace(REFERENCE, (whole) => whole.replace(/\d+/g, "#"));
}

export function typedNumbers(formula) {
  const text = formula.replace(STRING, '""').replace(SHEET_QUOTED, "S!").replace(CALENDAR, "D()");
  const out = [];
  for (const m of text.matchAll(NUMBER)) {
    const v = Number(m[1]) / (m[2] ? 100 : 1);
    if ((Number.isInteger(v) && v >= 0 && v <= 12) || PLAIN.has(v) || v < 1e-6) continue;
    out.push(m[0]);
  }
  return out;
}


const REPEATED = 4;
const SERIES = [/^=\+?R\[-1\]C\[0\](\s*[+-]\s*\d+(\.\d+)?)?\s*$/, /^=\+?R\[0\]C\[-1\](\s*[+-]\s*\d+(\.\d+)?)?\s*$/];
const ARITHMETIC = /^=[\d\s.,+\-*/%()^]*$/;
const isError = (v) => typeof v === "string" && ERRORS.some((e) => v.startsWith(e));

// lint._errors: the formulas in error, one list per copied formula and value, and how many only pass an error on
function formulaErrors(formulas, values, rel) {
  const bad = [...formulas.keys()].filter((k) => isError(values.get(k))), rows = new Map();
  for (const [k, v] of values) {
    if (!isError(v)) continue;
    const [sheet, ref] = split(k), [c, r] = cellOf(ref);
    if (!rows.has(sheet)) rows.set(sheet, new Map());
    if (!rows.get(sheet).has(c)) rows.get(sheet).set(c, []);
    rows.get(sheet).get(c).push(r);
  }
  for (const cols of rows.values()) for (const r of cols.values()) r.sort((a, b) => a - b);
  const readsError = (k) => {
    const [sheet, ref] = split(k), [c0, r0] = cellOf(ref);
    for (const a of references(formulas.get(k), sheet)) {
      for (const [c, r] of rows.get(a.sheet) ?? []) {
        if (c < a.col1 || c > a.col2) continue;
        let lo = 0, hi = r.length;
        while (lo < hi) { const mid = (lo + hi) >> 1; if (r[mid] < a.row1) lo = mid + 1; else hi = mid; }
        if (lo < r.length && r[lo] <= a.row2 && !(a.sheet === sheet && c === c0 && r[lo] === r0 && (lo + 1 === r.length || r[lo + 1] > a.row2))) return true;
      }
    }
    return false;
  };
  let roots = bad.filter((k) => !readsError(k));
  if (!roots.length) roots = bad;
  const at = new Map(roots.map((k) => { const [s, ref] = split(k), [c, r] = cellOf(ref); return [k, [s, r, c]]; }));
  const order = [...roots].sort((x, y) => { const a = at.get(x), b = at.get(y); return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] - b[1] || a[2] - b[2]; });
  const groups = new Map();
  for (const k of order) {
    const id = `${at.get(k)[0]}\t${rel.get(k)}\t${values.get(k)}`;
    if (groups.has(id)) groups.get(id).push(k); else groups.set(id, [k]);
  }
  return [[...groups.values()], bad.length - roots.length];
}

// formulas, values: Maps key -> "=..." / value, as readBook gives them. Returns { findings: [{ sheet, cell, kind,
// detail, fix }], formulas, mistakes, notes, counts, ok }, in sheet, kind, row, column order.
export function lint(formulas, values) {
  const rel = new Map();
  for (const [k, f] of formulas) { const [c, r] = cellOf(split(k)[1]); rel.set(k, relativeFormula(f, c, r)); }
  const found = new Map();
  // each finding also carries its parts, for a page that words it in another language: formula, other (the
  // neighbour's formula), axis (0 above, 1 to the left), value, left (cells a total leaves out), typed (numbers)
  const add = (k, kind, detail, parts = {}) => { const id = `${k}\t${kind}`; if (!found.has(id)) { const [sheet, cell] = split(k); found.set(id, { sheet, cell, kind, detail, formula: formulas.get(k) ?? null, fix: "", ...parts }); } };
  const filled = new Set(formulas.keys());
  for (const [k, v] of values) if (v != null && v !== "") filled.add(k);
  const lines = new Map();
  for (const k of filled) {
    const [sheet, ref] = split(k), [c, r] = cellOf(ref);
    for (const [id, at] of [[`${sheet}\t0\t${c}`, r], [`${sheet}\t1\t${r}`, c]]) {
      if (!lines.has(id)) lines.set(id, new Map());
      lines.get(id).set(at, k);
    }
  }
  const form = (line, i) => { const k = line.get(i); return k ? rel.get(k) ?? null : null; };
  // lint.copy_of: the neighbour's formula filled into this cell, if it lands on the neighbour's pattern
  const copyOf = (other, k) => {
    const [c0, r0] = cellOf(split(other)[1]), [c1, r1] = cellOf(split(k)[1]);
    const f = shiftFormula(formulas.get(other), r1 - r0, c1 - c0);
    return /[A-Z]0(?!\d)|[A-Z]{4}\d/.test(f.replace(STRING, '""')) || relativeFormula(f, c1, r1) !== rel.get(other) ? "" : f;
  };
  const copiedAcross = (k, axis) => {
    const [sheet, ref] = split(k), [c, r] = cellOf(ref);
    const [line, i] = axis === 0 ? [lines.get(`${sheet}\t1\t${r}`), c] : [lines.get(`${sheet}\t0\t${c}`), r];
    return [line.get(i - 1), line.get(i + 1)].some((o) => o && rel.has(o)
      && (rel.get(o) === rel.get(k) || formulaFamily(formulas.get(o)) === formulaFamily(formulas.get(k))));
  };
  const readsLine = (k, axis) => {
    const [sheet, ref] = split(k), [c, r] = cellOf(ref);
    return references(formulas.get(k), sheet).some((a) => a.sheet === sheet
      && (axis === 0 ? a.col1 <= c && c <= a.col2 : a.row1 <= r && r <= a.row2));
  };
  // lint.cut_off: the neighbour's formula says nothing about this cell (a running series, arithmetic, a lost reference)
  const cutOff = (k, other, axis) => (SERIES[axis].test(rel.get(other)) && (!rel.has(k) || SERIES[axis].test(rel.get(k))))
    || ARITHMETIC.test(formulas.get(other)) || formulas.get(other).includes("#REF!");
  // columns before rows, as in lint.py, so a cell out of pattern both ways is reported against the cell above it
  const byAxis = [...lines].sort((a, b) => Number(a[0].split("\t")[1]) - Number(b[0].split("\t")[1]));
  for (const [id, line] of byAxis) {
    const axis = Number(id.split("\t")[1]), forms = new Map();
    for (const k of line.values()) if (rel.has(k)) forms.set(rel.get(k), (forms.get(rel.get(k)) ?? 0) + 1);
    for (const [i, k] of line) {
      const d = form(line, i - 1);
      if (d == null || form(line, i + 1) !== d) continue;
      if (form(line, i - 2) !== d && form(line, i + 2) !== d) continue;
      if (cutOff(k, line.get(i - 1), axis)) continue;
      if (rel.has(k)) {
        if (rel.get(k) !== d && forms.get(rel.get(k)) < REPEATED && !SUBTOTAL.test(formulas.get(k)) && !copiedAcross(k, axis)
          && !(readsLine(k, axis) && !readsLine(line.get(i - 1), axis))) {
          add(k, "inconsistent", `${formulas.get(k)}, where the cell ${NEXT[axis]} holds ${formulas.get(line.get(i - 1))}`,
            { other: formulas.get(line.get(i - 1)), axis, fix: copyOf(line.get(i - 1), k) });
        }
      } else if (isNumber(values.get(k))) {
        add(k, "pasted", `${values.get(k)}, where the cell ${NEXT[axis]} holds ${formulas.get(line.get(i - 1))}`,
          { other: formulas.get(line.get(i - 1)), axis, value: values.get(k), fix: copyOf(line.get(i - 1), k) });
      }
    }
  }
  for (const [k, f] of formulas) {
    const m = SUMS.exec(f);
    if (!m) continue;
    const [sheet, ref] = split(k), [col, row] = cellOf(ref);
    const [c1, r1] = cellOf(m[1].replaceAll("$", "")), [c2, r2] = cellOf(m[2].replaceAll("$", ""));
    let last, gap;
    if (c1 === c2 && c2 === col && r1 < r2 && row - 3 <= r2 && r2 < row - 1) {
      last = key(sheet, `${columnLetters(col)}${r2}`);
      gap = []; for (let r = r2 + 1; r < row; r++) gap.push(key(sheet, `${columnLetters(col)}${r}`));
    } else if (r1 === r2 && r2 === row && c1 < c2 && col - 3 <= c2 && c2 < col - 1) {
      last = key(sheet, `${columnLetters(c2)}${row}`);
      gap = []; for (let c = c2 + 1; c < col; c++) gap.push(key(sheet, `${columnLetters(c)}${row}`));
    } else continue;
    if (gap.every((g) => (rel.has(g) && rel.get(g) === rel.get(last))
      || (!rel.has(last) && !rel.has(g) && isNumber(values.get(g)) && isNumber(values.get(last))))) {
      const left = gap.length === 1 ? split(gap[0])[1] : `${split(gap[0])[1]}:${split(gap.at(-1))[1]}`;
      const [, dc, , dr] = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/.exec(m[2]), [lc, lr] = cellOf(split(gap.at(-1))[1]);
      const at = m.index + m[0].lastIndexOf(m[2]);
      add(k, "short_total", `${f} leaves out ${left}`, { left, fix: f.slice(0, at) + dc + columnLetters(lc) + dr + lr + f.slice(at + m[2].length) });
    }
  }
  const [errors, inherited] = formulaErrors(formulas, values, rel);
  for (const [first, ...rest] of errors) {
    const v = values.get(first), more = rest.length ? ` (and ${rest.length} ${rest.length === 1 ? "copy" : "copies"})` : "";
    add(first, "error", `${formulas.get(first)} gives ${v}${more}`, { value: v, copies: rest.map((k) => split(k)[1]) });
  }
  for (const [k, f] of formulas) {
    const typed = typedNumbers(f);
    if (typed.length) add(k, "hardcoded", `${typed.join(", ")} in ${f}`, { typed });
  }
  const order = Object.fromEntries(LINT_KINDS.map((k, i) => [k, i]));
  const place = (x) => { const [c, r] = cellOf(x.cell); return [x.sheet, order[x.kind], r, c]; };
  const findings = [...found.values()].sort((a, b) => {
    const p = place(a), q = place(b);
    for (let i = 0; i < 4; i++) if (p[i] !== q[i]) return p[i] < q[i] ? -1 : 1;
    return 0;
  });
  const mistakes = findings.filter((x) => MISTAKES.includes(x.kind)), notes = findings.filter((x) => !MISTAKES.includes(x.kind));
  const counts = Object.fromEntries(LINT_KINDS.map((k) => [k, findings.filter((x) => x.kind === k).length]));
  return { findings, formulas: formulas.size, mistakes, notes, counts, inherited, ok: !mistakes.length };
}

// ---- the report to send (excel_twin.report) ----------------------------------------------------------------
export const VERSION = "0.7.0";
const CELL_KINDS = ["mistake", "note", "formula", "number", "text"];
const shownValue = (v) => String(v);

// The content of the HTML report, built exactly as report.data in Python builds it (same keys, same order), so the
// page and the package write the same bytes for the same workbook. book: readBook's result; found: lint(...).
export function reportData(book, found, file, lang = "en", version = VERSION) {
  const names = new Map(book.sheetNames.map((n) => [n.toUpperCase(), n]));
  const name = (s) => names.get(s) ?? s;
  const marks = new Map();
  for (const x of found.findings) {
    const k = key(x.sheet, x.cell);
    marks.set(k, MISTAKES.includes(x.kind) ? 0 : marks.get(k) ?? 1);
    for (const c of x.copies ?? []) marks.set(key(x.sheet, c), 0);
  }
  const cells = new Map();
  const put = (k, kind) => {
    const [s, ref] = split(k), [c, r] = cellOf(ref);
    if (!cells.has(s)) cells.set(s, new Map());
    cells.get(s).set(r * 20000 + c, [r, c, marks.get(k) ?? kind]);
  };
  for (const [k, v] of book.values) if (!book.formulas.has(k) && v != null && v !== "") put(k, isNumber(v) ? 3 : 4);
  for (const k of book.formulas.keys()) put(k, 2);
  const order = [...names.keys(), ...[...cells.keys()].filter((s) => !names.has(s)).sort()];
  const sheets = [];
  for (const s of order) {
    const grid = cells.get(s);
    if (!grid || !grid.size) continue;
    const runs = [];
    for (const [r, c, kind] of [...grid.values()].sort((a, b) => a[0] - b[0] || a[1] - b[1])) {
      const last = runs.at(-1);
      if (last && last[0] === r && last[1] + last[2] === c && last[3] === kind) last[2] += 1;
      else runs.push([r, c, 1, kind]);
    }
    let rows = 0, cols = 0;      // a loop, not Math.max(...cells): a long sheet would overflow the call stack
    for (const [r, c] of grid.values()) { if (r > rows) rows = r; if (c > cols) cols = c; }
    sheets.push({ name: name(s), rows, cols,
      mistakes: found.mistakes.filter((x) => x.sheet === s).length, notes: found.notes.filter((x) => x.sheet === s).length, runs });
  }
  const findings = found.mistakes.map((x) => ({ sheet: name(x.sheet), cell: x.cell, kind: x.kind, axis: x.axis ?? 0,
    here: x.kind === "pasted" ? shownValue(x.value) : x.formula ?? "", other: x.other ?? "", left: x.left ?? "",
    value: x.kind === "error" ? String(x.value) : "", fix: x.fix ?? "", copies: x.copies?.length ?? 0 }));
  return { file, lang, version, formulas: found.formulas, mistakes: found.mistakes.length, notes: found.notes.length,
    inherited: found.inherited, sheets, findings, groups: noteGroups(found.notes).map((g) => ({ sheet: name(g.sheet), cells: g.cells, n: g.n, typed: g.typed, formula: g.formula })) };
}

// Lint.note_groups: the numbers typed in formulas, one entry per run of cells in a column with the same numbers.
export function noteGroups(notes) {
  // Like Lint.note_groups: runs down a column first, then the cells left alone joined along their row.
  const down = [], open = new Map();
  for (const x of notes) {
    const [col, row] = cellOf(x.cell), typed = x.typed.join(", "), k = `${x.sheet}\t${col}\t${typed}`, run = open.get(k);
    if (run && run.row2 === row - 1) { run.row2 = row; continue; }
    const fresh = { sheet: x.sheet, typed, col1: col, row1: row, col2: col, row2: row, formula: x.formula };
    open.set(k, fresh);
    down.push(fresh);
  }
  const key = (r) => [r.sheet, r.typed, r.row1, r.col1];
  const cmp = (a, b) => { const x = key(a), y = key(b); for (let i = 0; i < 4; i++) { if (x[i] < y[i]) return -1; if (x[i] > y[i]) return 1; } return 0; };
  const across = [];
  for (const x of down.filter((r) => r.row1 === r.row2).sort(cmp)) {
    const last = across[across.length - 1];
    if (last && last.sheet === x.sheet && last.typed === x.typed && last.row1 === x.row1 && last.col2 === x.col1 - 1) last.col2 = x.col1;
    else across.push(x);
  }
  const out = [...down.filter((r) => r.row1 !== r.row2), ...across].map((r) => {
    const a = `${columnLetters(r.col1)}${r.row1}`, b = `${columnLetters(r.col2)}${r.row2}`;
    return { sheet: r.sheet, cells: a === b ? a : `${a}:${b}`, n: (r.row2 - r.row1 + 1) * (r.col2 - r.col1 + 1), typed: r.typed, formula: r.formula, row: r.row1, col: r.col1 };
  });
  out.sort((a, b) => (a.sheet < b.sheet ? -1 : a.sheet > b.sheet ? 1 : a.row - b.row || a.col - b.col));
  return out.map(({ row, col, ...g }) => g);
}

// The report page: the template (web/report.html, the same file as src/excel_twin/report.html) with the data in it.
export function reportHtml(template, data) {
  const json = JSON.stringify(data).replaceAll("<", "\\u003c").replaceAll("\u2028", "\\u2028").replaceAll("\u2029", "\\u2029");
  return template.replace("__EXCEL_TWIN_REPORT__", () => json);
}
