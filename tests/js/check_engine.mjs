// Replays tests/fixtures/js_vectors.json with web/engine.js and web/book.js and fails at the first value that differs
// from the Python package: Excel's rounding, the references read from 880 formulas of the portfolio, and the check
// and the coverage of tests/fixtures/example.xlsx, read the way the page reads a file. The page and the library
// cannot drift apart.
import { readFileSync } from "node:fs";
import { readBook, parseSheet } from "../../web/book.js";
import { check, coverage, diffBooks, excelRound, references, shiftFormula } from "../../web/engine.js";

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
same([...named.names.keys()].sort(), ["BASE", "MODEL!LOCAL"], "defined names");
same(coverage(named.formulas).covered.size, 1, "without names");
same(coverage(named.formulas, undefined, named.names).share, 1, "with names");
same(references('=RATE(1,2,3)+Rate!A1+"Rate"', "S", new Map([["RATE", [{ sheet: "S", col1: 2, row1: 1, col2: 2, row2: 1 }]]])).length, 1,
  "a name is not a function, a sheet or a string");

// two versions: the same changes test_diff.py expects from Python
const v2 = await readBook(readFileSync(new URL("../fixtures/example_v2.xlsx", import.meta.url)));
const d = diffBooks(book, v2);
same(d.changes.map((x) => [x.kind, x.sheet, x.cell, x.before, x.after]), [
  ["inputs", "MODEL", "B1", "22.83", "4"], ["pasted", "MODEL", "B3", "=ROUND(B1*B2,2)", "34.25"],
  ["changed", "MODEL", "B4", '=IF(B3>30,"high","low")', '=IF(B3>40,"high","low")'], ["overwritten", "MODEL", "B5", "=B3/B2", "1"]], "diff");
same(diffBooks(book, book).changes.length, 0, "a book compared with itself");

// shared formulas, as Excel writes a block filled down and across
same(shiftFormula("=B2*$C$1+Data!D2:D4&\"A1\"", 3, 1), "=C5*$C$1+Data!E5:E7&\"A1\"", "shared formula");
same(shiftFormula("=SUM($A2:A$9)+INDEX($L:$L,2)", 2, 2), "=SUM($A4:C$9)+INDEX($L:$L,2)", "mixed references");
const values = new Map(), formulas = new Map();
parseSheet('<sheetData><row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">A2*2</f><v>2</v></c><c r="C2" t="s"><v>0</v></c></row>'
  + '<row r="3"><c r="B3"><f t="shared" si="0"/><v>4</v></c><c r="C3" t="e"><v>#DIV/0!</v></c><c r="D3"><f>TRUE()</f><v>1</v></c></row></sheetData>',
  "S", ["text"], values, formulas);
same([...formulas], [["S\tB2", "=A2*2"], ["S\tB3", "=A3*2"]], "shared formulas expanded, booleans skipped");
same([...values], [["S\tB2", 2], ["S\tC2", "text"], ["S\tB3", 4], ["S\tC3", "#DIV/0!"], ["S\tD3", 1]], "cell values");

console.log(`${checked} of ${checked} values agree with the Python package`);
