// Replays tests/fixtures/js_vectors.json with web/engine.js and web/book.js and fails at the first value that differs
// from the Python package: Excel's rounding, the references read from 880 formulas of the portfolio, and the check
// and the coverage of tests/fixtures/example.xlsx, read the way the page reads a file. The page and the library
// cannot drift apart.
import { readFileSync } from "node:fs";
import { readBook, parseSheet } from "../../web/book.js";
import { explain, guideDocument, guideHtml } from "../../web/explain.js";
import { Follower } from "../../web/follow.js";
import { check, columnLetters, coverage, diffBooks, excelRound, formulaFamily, lint, namesOf, references, relativeFormula, reportData, reportHtml, shiftFormula, typedNumbers } from "../../web/engine.js";
import { say, tree } from "../../web/words.js";

const v = JSON.parse(readFileSync(new URL("../fixtures/js_vectors.json", import.meta.url), "utf-8"));
let checked = 0;
const same = (a, b, what) => {
  if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${what}: ${JSON.stringify(a)} != ${JSON.stringify(b)}`);
  checked += 1;
};

for (const [x, d, want] of v.round) same(excelRound(x, d), want, `ROUND(${x}, ${d})`);
for (const c of v.references) {
  same(references(c.formula, c.sheet).map((a) => [a.sheet, a.col1, a.row1, a.col2, a.row2]), c.areas, `${c.sheet}: ${c.formula}`);
}

const book = await readBook(readFileSync(new URL("../fixtures/example.xlsx", import.meta.url)));
const r = check(book.values);
const c = coverage(book.formulas);
const e = v.example;
same(r.checks, e.checks, "checks");
same(r.mismatches.map((m) => [m.area, m.item, m.python, m.workbook]), e.mismatches, "mismatches");
same(r.formulaErrors.length, e.formula_errors, "formula errors");
same(r.summary, e.summary, "summary cell");
same(r.ok, e.ok, "verdict");
same(c.formulas, e.formulas, "formulas");
same([...c.covered].sort(), e.covered, "covered");
same(c.bySheet, e.by_sheet, "by sheet");

// defined names, in the workbook tests/test_coverage_mutate.py builds (tests/fixtures/named.xlsx)
const named = await readBook(readFileSync(new URL("../fixtures/named.xlsx", import.meta.url)));
const names = namesOf(named);
same([...names.keys()].sort(), ["BASE", "MODEL!LOCAL"], "defined names");
same(coverage(named.formulas).covered.size, 1, "without names");
same(coverage(named.formulas, undefined, names).share, 1, "with names");
same(references('=RATE(1,2,3)+Rate!A1+"Rate"', "S", new Map([["RATE", [{ sheet: "S", col1: 2, row1: 1, col2: 2, row2: 1 }]]])).length, 1,
  "a name is not a function, a sheet or a string");

// two versions: the same changes test_diff.py expects from Python
const v2 = await readBook(readFileSync(new URL("../fixtures/example_v2.xlsx", import.meta.url)));
const d = diffBooks(book, v2);
same(d.changes.map((x) => [x.kind, x.sheet, x.cell, x.before, x.after]), [
  ["inputs", "MODEL", "B1", "22.83", "4"], ["pasted", "MODEL", "B3", "=ROUND(B1*B2,2)", "34.25"],
  ["changed", "MODEL", "B4", '=IF(B3>30,"high","low")', '=IF(B3>40,"high","low")'], ["overwritten", "MODEL", "B5", "=B3/B2", "1"]], "diff");
same(diffBooks(book, book).changes.length, 0, "a book compared with itself");
// a deleted sheet loses its formulas, a renamed one does not (test_diff.py)
const sheets = (o) => ({ formulas: new Map(Object.entries(o.f)), values: new Map(Object.entries(o.v)) });
const two = sheets({ f: { "COSTS\tB1": "=S!A1*2" }, v: { "S\tA1": 2, "COSTS\tA1": "Total", "COSTS\tB1": 4 } });
const gone = diffBooks(two, sheets({ f: {}, v: { "S\tA1": 2 } }));
same([gone.ok, gone.changes.map((x) => [x.kind, x.sheet, x.cell])], [false, [["cleared", "COSTS", "B1"]]], "deleted sheet");
const moved = diffBooks(two, sheets({ f: { "COSTS 2027\tB1": "=S!A1*2" }, v: { "S\tA1": 2, "COSTS 2027\tB1": 4 } }));
same([moved.ok, moved.changes.length, moved.sheetsAdded], [true, 0, ["COSTS 2027"]], "renamed sheet");

// shared formulas, as Excel writes a block filled down and across
same(shiftFormula("=B2*$C$1+Data!D2:D4&\"A1\"", 3, 1), "=C5*$C$1+Data!E5:E7&\"A1\"", "shared formula");
same(shiftFormula("=SUM(3:$5)+Qualità!B2", 1, 1), "=SUM(4:$5)+Qualità!C3", "whole rows and an accented sheet");
same(shiftFormula("=SUM($A2:A$9)+INDEX($L:$L,2)", 2, 2), "=SUM($A4:C$9)+INDEX($L:$L,2)", "mixed references");
const cells = parseSheet('<sheetData><row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">A2*2</f><v>2</v></c><c r="C2" t="s"><v>0</v></c></row>'
  + '<row r="3"><c r="B3"><f t="shared" si="0"/><v>4</v></c><c r="C3" t="e"><v>#DIV/0!</v></c><c r="D3"><f>TRUE()</f><v>1</v></c></row></sheetData>',
  "S", ["text"]);
same([...cells.formulas], [["S\tB2", "=A2*2"], ["S\tB3", "=A3*2"]], "shared formulas expanded, booleans skipped");
same([...cells.values], [["S\tB2", 2], ["S\tC2", "text"], ["S\tB3", 4], ["S\tC3", "#DIV/0!"], ["S\tD3", 1]], "cell values");

// odd shapes of real workbooks (tests/fixtures/odd/make.py): the page reads all but the encrypted one, and gives
// the same formulas and values the Python package gives where openpyxl can read the file (tests/test_odd_files.py)
const odd = async (name) => readBook(readFileSync(new URL(`../fixtures/odd/${name}`, import.meta.url)));
const plain = { formulas: [["MODEL\tB1", "=1+1"], ["MODEL\tB2", "=B1*3"]],
  values: [["MODEL\tA1", "="], ["MODEL\tB1", 2], ["MODEL\tA2", "=SUM(1)"], ["MODEL\tB2", 6]] };
for (const name of ["text_equals.xlsx", "backslash.xlsx", "strict.xlsx"]) {
  const b = await odd(name);
  same([...b.formulas], plain.formulas, `${name} formulas`);
  same([...b.values], plain.values, `${name} values`);
  same(diffBooks(b, b).changes.length, 0, `${name} against itself`);
}
const pre = await odd("prefixed.xlsx");
same(pre.sheetNames, ["Model"], "prefixed sheet");
same([...pre.formulas], [["MODEL\tB1", "=3*4"]], "prefixed formulas");
same([...pre.values], [["MODEL\tA1", "a\nb & <c>"], ["MODEL\tB1", 12], ["MODEL\tA2", "2026-12-23"], ["MODEL\tB2", "Tokyo"]],
  "prefixed values");
const refused = await odd("encrypted.xlsx").then(() => "", (e) => e.message);
same(/password-protected/.test(refused), true, "encrypted file refused with a reason");

// what stands for a reference: names, tables, runs of sheets, OFFSET and INDIRECT (tests/test_follow.py)
const follow = await readBook(readFileSync(new URL("../fixtures/follow/follow.xlsx", import.meta.url)));
const areaText = (a) => {
  const first = `${columnLetters(a.col1)}${a.row1}`, last = `${columnLetters(a.col2)}${a.row2}`;
  return `${a.sheet}!${first}${last === first ? "" : `:${last}`}`;
};
JSON.parse(readFileSync(new URL("../fixtures/follow/cases.json", import.meta.url), "utf-8")).cases.forEach(([formula, cells, complete], i) => {
  const reads = new Follower(follow).reads(formula, `CALC\tA${i + 1}`);
  same(follow.formulas.get(`CALC\tA${i + 1}`), formula, `formula in A${i + 1}`);
  same([[...new Set(reads.areas.map(areaText))].sort(), reads.complete], [[...cells].sort(), complete], `reads of ${formula}`);
});
for (const text of ["=[@Q1]", "=Sales[@Q1]", "=Sales[[#This Row],[Q1]]"]) {
  same(new Follower(follow).reads(text, "DATA\tC3").areas.map(areaText), ["DATA!B3"], text);
}
const reached = coverage(follow.formulas, undefined, null, follow);
same([...reached.covered].filter((k) => k.startsWith("DATA")).sort(), ["DATA\tC2", "DATA\tC3", "DATA\tC4", "DATA\tH2"], "coverage through a table and an array");
same(follow.shared.get("DATA\tC4"), "DATA\tC2", "a formula stored as a copy");

// a ZIP64 archive, as writers that stream make it (the sizes are in the extra fields)
const zip64 = await readBook(readFileSync(new URL("../fixtures/odd/zip64.xlsx", import.meta.url)));
same([...zip64.values], plain.values, "ZIP64 archive");

// lint: the relative form, family and typed numbers of the portfolio's formulas, and every finding of a small order
// sheet with one of each mistake (tests/lint_vectors.py, tests/fixtures/lint/make.py)
const lv = JSON.parse(readFileSync(new URL("../fixtures/lint/vectors.json", import.meta.url), "utf-8"));
for (const c of lv.formulas) {
  same(relativeFormula(c.formula, c.col, c.row), c.relative, `relative ${c.formula}`);
  same(formulaFamily(c.formula), c.family, `family ${c.formula}`);
  same(typedNumbers(c.formula), c.numbers, `numbers ${c.formula}`);
  const [rows, cols, shifted] = c.shift;
  if (shifted !== null) same(shiftFormula(c.formula, rows, cols), shifted, `shift ${c.formula}`);
}
for (const [i, c] of lv.rules.entries()) {
  const map = (o) => new Map(Object.entries(o).map(([k, v]) => [`S\t${k}`, v]));
  const found = lint(map(c.formulas), map(c.values));
  same(found.findings.map((x) => [x.cell, x.kind, x.detail, x.fix, x.copies ?? []]), c.findings, `lint rule ${i}`);
  same(found.inherited, c.inherited, `inherited errors ${i}`);
}
const orders = await readBook(readFileSync(new URL("../fixtures/lint/mistakes.xlsx", import.meta.url)));
const ordersLint = lint(orders.formulas, orders.values);
same(ordersLint.findings.map((x) => [x.sheet, x.cell, x.kind, x.fix]), lv.mistakes, "lint findings");
// the report: the same content, hence the same page, as `excel-twin lint mistakes.xlsx --html` writes
same(reportData(orders, ordersLint, "mistakes.xlsx", "it"), lv.report, "report data");
const plan = await readBook(readFileSync(new URL("../fixtures/lint/plan.xlsx", import.meta.url)));
same(reportData(plan, lint(plan.formulas, plan.values), "plan.xlsx", "en"), lv.plan, "plan report data");
const template = readFileSync(new URL("../../web/report.html", import.meta.url), "utf-8");
if (!reportHtml(template, lv.report).includes('"fix":"=B3*C3"')) throw new Error("report page without its data");

// the guide: every kind of formula in words, and the guide to five workbooks, as `excel-twin explain` writes it
const words = JSON.parse(readFileSync(new URL("../../web/words.json", import.meta.url), "utf-8"));
const gv = JSON.parse(readFileSync(new URL("../fixtures/guide/vectors.json", import.meta.url), "utf-8"));
for (const [formula, want] of gv.wording) {
  const node = tree(formula, () => ["ref", "label", "X", ""]);
  same(node && [say(node, words, "en"), say(node, words, "it")], want, `in words ${formula}`);
}
for (const [name, want] of Object.entries(gv.guides)) {
  const facts = explain(await readBook(readFileSync(new URL(`../fixtures/${name}`, import.meta.url))), name.split("/").at(-1));
  same(facts, want.facts, `guide to ${name}`);
  for (const lang of ["en", "it"]) {
    const page = guideHtml(guideDocument(facts, words, lang), words, lang);
    same(page.slice(page.indexOf("<body>")), want[lang], `guide to ${name} (${lang})`);
  }
}

console.log(`${checked} of ${checked} values agree with the Python package`);
