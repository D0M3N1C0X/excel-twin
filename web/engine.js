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
const REFERENCE = /(?<![A-Za-z0-9_.$'])(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}(?=:))(?::(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}))?(?![A-Za-z0-9_(!])/g;
const STRING = /"(?:[^"]|"")*"/g;
// A defined name: the same expression as coverage.NAME in Python.
const NAME = /(?<![A-Za-z0-9_.$'!\\])([A-Za-z_\\][A-Za-z0-9_.]*)(?![A-Za-z0-9_.(!\[])/g;
export const MAX_ROW = 1048576;

export function columnNumber(letters) { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
export function columnLetters(n) { let s = ""; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; }
function corner(ref, whole) {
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
    const [c1, r1] = corner(a, 1), [c2, r2] = corner(b, MAX_ROW);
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
    const move = (ref) => ref.replace(/^(\$?)([A-Z]{1,3})(\$?)(\d*)$/, (_, dc, letters, dr, row) =>
      dc + (dc ? letters : columnLetters(columnNumber(letters) + dCol)) + dr + (row === "" ? "" : dr ? row : String(Number(row) + dRow)));
    return (name != null ? `${name}!` : "") + move(a) + (b != null ? `:${move(b)}` : "");
  }))).join("");
}
