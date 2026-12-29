<a href="https://d0m3n1c0x.github.io/excel-twin/tool/"><img src="https://raw.githubusercontent.com/D0M3N1C0X/excel-twin/main/site-assets/cover.svg" alt="Same number, two answers. excel-twin proves a spreadsheet matches the Python model behind it." width="100%"></a>

<p align="center">
  <a href="https://d0m3n1c0x.github.io/excel-twin/tool/"><b>Try it in the browser</b></a> ·
  <a href="#use"><b>Use it</b></a> ·
  <a href="#what-a-check-catches">What it catches</a> ·
  <a href="#the-idea">How it works</a> ·
  <a href="#used-in">Where it runs</a> ·
  <a href="CHANGELOG.md">Changelog</a> ·
  <a href="CONTRIBUTING.md">Contribute</a>
</p>

<p align="center">
  <a href="https://github.com/D0M3N1C0X/excel-twin/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/D0M3N1C0X/excel-twin/actions/workflows/ci.yml/badge.svg"></a>
  <img alt="Python 3.12+" src="https://img.shields.io/badge/python-3.12%2B-0071e3">
  <img alt="Typed" src="https://img.shields.io/badge/typing-strict%20mypy-5e5ce6">
  <img alt="MIT licence" src="https://img.shields.io/badge/licence-MIT-6e6e73">
</p>

<p align="center">
  <a href="https://d0m3n1c0x.github.io/excel-twin/"><img src="site-assets/demo.gif" width="860" alt="The browser demo on the sales plan of excel-twin example --plan: three likely mistakes listed with the formula each cell should probably hold, the map of the sheet with the mistakes in red, the guide to the workbook in plain words, and the report downloaded"></a>
</p>

## Why this matters

Finance and HR teams receive models as Excel workbooks, because that is the file they can open, audit and change.
When the analysis behind it was built in pandas, the two engines can drift apart: a formula typed once and never
checked, a rounding rule that differs, a range that stops one row short. Nobody notices until a number in a board
pack is wrong. **excel-twin makes the workbook prove it agrees with the model**, figure by figure, on every change.
It is the small toolkit behind the reconciliation in eleven of my analysis repositories (11,020 figures checked in all),
extracted so each one tests the same way.
Agreement proves the two are consistent, not that either is right: a mistake made the same way in both passes. That
is why each repository also tests its methods on data where the answer is known.

## The idea

The workbook carries a **Reconciliation** sheet: one row per figure, with the value Python computed next to a
live formula that points at the cell which should equal it, and a match column.

| Area | Item | | Python value | Workbook value | Difference | Match |
|---|---|---|---:|---:|---:|---|
| Model | Revenue | | 34.25 | `=Model!B3` | 0 | Yes |

A spreadsheet engine calculates the file, and excel-twin fails if any match cell is not *Yes* or any cell
anywhere holds a formula error (`#REF!`, `#DIV/0!`, …).

## What's in it

| Module | Does |
|---|---|
| `reconcile` | The sheet's layout (`Layout`, configurable: sheet name, columns, the word for a match) and `check`, which returns a `Report` |
| `evaluate` | Reads values a spreadsheet saved, or calculates every formula in pure Python with [`formulas`](https://pypi.org/project/formulas/), with Excel's `ROUND` |
| `recalc` | Recalculates a copy with LibreOffice through a one-line Basic macro in a throwaway profile, for CI |
| `determinism` | Byte-stable `.xlsx`: fixed zip timestamps and document dates, and a content comparison that ignores compression |
| `workbook` | Reads a workbook in one streaming pass: formulas, saved values, names, tables and spilled arrays |
| `follow` | What a formula reads when its text alone does not say: names, table columns, runs of sheets, `OFFSET` and `INDIRECT` |
| `coverage` | Which formulas the Reconciliation sheet reaches, following everything a formula reads back from every checked cell, and which it never compares |
| `write` | `Reconciliation`: builds the sheet from (cell, Python value) pairs, with formulas, match column and summary |
| `example` | The payroll behind `excel-twin example`, built right or with one formula typed wrong, and the sales plan behind `--plan` |
| `lint` | Mistakes any workbook shows by itself: a formula that breaks its block, a number among copied formulas, a short total, formula errors, each with the formula the cell should probably hold; numbers typed inside formulas as notes |
| `explain` | A guide to a workbook in plain words: what was typed in, each calculation once, the results, which sheet reads which. By fixed rules, with no AI |
| `words` | A formula as a sentence, in English and Italian (`words.json` holds the words) |
| `report` | The lint as one HTML file to send: the mistakes with their likely fix and a map of each sheet, readable offline |
| `text` | A workbook as text, one line per cell, so `git diff` shows which cells changed instead of "Binary files differ" |
| `diff` | What changed between two versions of a workbook, cell by cell; fails when a formula was pasted over, overwritten or deleted |
| `mutate` | Plants one known error in a copy (seven kinds, from a range one row short to a value pasted over its formula), to measure what the check can see |

## One bug it corrects

`formulas` rounds half-cent ties down: `ROUND(34.245, 2)` gives 34.24, because 34.245 × 100 is
3424.4999… in binary. Excel and LibreOffice give 34.25: they cut to 15 significant digits first.
excel-twin replaces `ROUND` with the Excel behaviour, so a Python check agrees with the spreadsheet a client
will open. Found in a payroll model where it moved three totals by one cent.

## What a check catches

A reconciliation that passes says the two engines agree, not that every formula was checked. To measure the
difference, [540 known errors](study/REPORT.md) of seven kinds were planted one at a time in the eleven workbooks
below, each copy recalculated by LibreOffice:

| | Errors that changed a value | Caught |
|---|---:|---:|
| In a formula a check reaches | 208 | **199 (96%)** |
| In a formula no check reaches | 35 | **3 (9%)**, only through a formula error |
| All | 243 | 202 (83%) |

The other 297 changed nothing on today's data, among them all 88 values pasted over their formula: right today,
wrong at the next refresh, invisible to any check. 32 of the 41 errors that got through sat in formulas no row
reaches, 18 of them on a cover, summary, timeline or dashboard. `excel-twin coverage` lists those formulas for any
workbook, and the [browser demo](https://d0m3n1c0x.github.io/excel-twin/tool/) shows them cell by cell.

The pasted values need a second check, one that looks at two versions instead of one. `excel-twin diff` compares a
workbook with its previous version (another file, or the last git commit) and fails when a formula became a fixed
number, was overwritten or was deleted. On the same 540 planted errors it failed **all 88 pasted values**, flagged
none of the 452 edited formulas as lost, and named the exact changed cell in every copy, including the 41 errors the
reconciliation let through ([study](study/REPORT.md#a-second-check-comparing-with-the-last-version)). The demo's
*Compare two versions* tab does the same with two files you open.

A third check needs no setup at all. `excel-twin lint` reads every formula with its neighbours and flags the cell that
breaks the pattern of its block: a formula that differs from the copies above and below it, a number typed between
copies of one formula, a total that stops a row short, and every formula error. On the same 540 errors it flagged
**322 (60%)** with no Reconciliation sheet and no earlier version, 25 of them among the 41 the reconciliation let
through, and gave **no false alarm in the 445,076 formulas** of the eleven workbooks as they are
([study](study/REPORT.md#a-third-check-the-workbook-on-its-own)).

On 1,154 workbooks other people made, 530 of them with formulas, it points at 141 cells in 37 workbooks and stays quiet
on the rest. Among them: a total of open orders that leaves out the last order, and 26 formulas nudged by a small typed
number, most likely to make the rounding agree. **[Read the whole story](https://d0m3n1c0x.github.io/excel-twin/study/)**,
with its charts and its limits.

## Use

### Any workbook, no setup

```bash
pip install "excel-twin[formulas] @ git+https://github.com/D0M3N1C0X/excel-twin@v0.9.0"
excel-twin lint model.xlsx              # likely mistakes, cell by cell; exit code 1 when there are any
excel-twin lint model.xlsx --notes      # also the numbers typed inside formulas (=B3*1.22), grouped by block
excel-twin lint model.xlsx --html report.html   # the same as one page to send, with a map of each sheet
```

```text
17 formulas read: 4 likely mistakes; numbers typed in 7 formulas, in 1 place
  Orders!D3  differs from the formulas around it: =B3*C2, where the cell above holds =B2*C2; probably =B3*C3
  Orders!D6  a number where the column has formulas: 20, where the cell above holds =B5*C5; probably =B6*C6
  Orders!D9  total leaves out cells: =SUM(D2:D7) leaves out D8; probably =SUM(D2:D8)
  Orders!D11  formula error: =1/(B11) gives #DIV/0!
```

The "probably" is the formula of the cell above (or to the left) filled into this one, exactly as Excel would fill
it, or the total run on to the cell before it. It is offered only where the pattern around the cell says so.

The report (`--html`, `--lang it` for Italian) is a single file that opens in any browser, offline, with nothing to
install: send it to whoever owns the workbook. Or drop the file on the
[browser demo](https://d0m3n1c0x.github.io/excel-twin/tool/), which shows the same list, a copy button for each fix,
the map, and downloads the same report, byte for byte. Nothing is uploaded.

### Understand a workbook somebody sent you

```bash
excel-twin explain model.xlsx                          # a guide in plain words, as Markdown
excel-twin explain model.xlsx --html guide.html        # the same as one page to send (--lang it for Italian)
```

The sales plan of `excel-twin example --plan` has 194 formulas, and the guide says it in seven lines:

| What | Where | In words | Formula in the first cell |
|---|---|---|---|
| Feb … Dec | D3:N16 (except 13 cells) | The cell to the left × (1 + “Monthly growth”), rounded to a whole number | `=ROUND(C3*(1+$Q$3),0)` |
| Year | O3:O16 | The sum of “Jan … Dec” | `=SUM(C3:N3)` |
| Share | P3:P16 | “Year” ÷ “Total” | `=O3/$O$17` |

Before that it lists the numbers somebody typed, with how many formulas depend on each; after it, the results where the
calculations end, and which sheet reads which. The names in quotes are the labels found next to the cells. It is written
by fixed rules, with no AI: the same file always gives the same guide, and a formula too long to say is shown as it is.
The [browser demo](https://d0m3n1c0x.github.io/excel-twin/tool/) writes the same guide under the map.

### See what changed in `git diff`

```bash
excel-twin text --setup      # once per clone: .gitattributes (commit it) and a line of git config
git diff                     # now cell by cell, instead of "Binary files differ"
```

```diff
 Payroll!A10  Total cost
-Payroll!G10  =ROUND(SUM(E5:G8),2)  → 70130.38
+Payroll!G10  70130.38
```

Each line is a cell: a formula with the value it last showed after the arrow, or a constant. Above, a total was
pasted over its formula: the same number, and the formula is gone. `git log -p` and pull request reviews in your
editor read workbooks the same way. `excel-twin diff` sorts the same changes and fails on a lost formula.

### Try the lint in one minute

```bash
excel-twin example plan.xlsx --plan                # a sales plan with no Reconciliation sheet and three slips in it
excel-twin lint plan.xlsx                          # H8 copied from the wrong row, K11 typed over its formula,
                                                   # F17 a total one line short: each with its likely fix
```

### Try the reconciliation in one minute

```bash
excel-twin example payroll.xlsx                    # a small payroll: model, workbook, Reconciliation sheet
excel-twin check payroll.xlsx --formulas           # 9 of 9 checks match
excel-twin example broken.xlsx --break             # the same payroll with one formula typed wrong
excel-twin check broken.xlsx --formulas            # 2 of 9 do not match: Chiara's charges and the total
```

Or open either file in the [browser demo](https://d0m3n1c0x.github.io/excel-twin/tool/): nothing is uploaded.

### Add a Reconciliation sheet to your own workbook

```python
import excel_twin as et
from openpyxl import load_workbook

wb = load_workbook("model.xlsx")
rec = et.Reconciliation()
rec.add("Model!B3", revenue, item="Revenue", area="Model")      # value your Python code computed
rec.add("Model!B9", headcount, item="Headcount")
rec.write(wb)                                                   # writes the sheet: formulas, match column, summary
wb.save("model.xlsx")
```

A pandas table is one line: `rec.add_frame(frame, "Summary!B3")` checks every cell of a DataFrame that
`frame.to_excel(writer, sheet_name="Summary", startrow=2, startcol=1)` wrote there, labelled "row · column".

Then check it, in Python or from the shell:

```python
report = et.check(et.values_from_formulas("model.xlsx"))          # pure Python
report = et.check(et.values_from_saved("recalculated.xlsx"),      # after LibreOffice or Excel
                  layout=et.Layout(sheet="Riconciliazione", yes="Sì"))
report.print()
assert report.ok
```

```bash
excel-twin recalc deliverables/model.xlsx build/        # LibreOffice
excel-twin check build/model.xlsx                        # saved values
excel-twin check deliverables/model.xlsx --recalc        # recalculate with LibreOffice, then check
excel-twin check deliverables/model.xlsx --formulas      # pure Python
excel-twin check model.xlsx --summary report.md          # also write the result as Markdown
excel-twin coverage deliverables/model.xlsx --min 0.9    # fail if fewer than 90% of formulas are reached
excel-twin same-as-git deliverables/model.xlsx           # rebuilt file has the committed content
excel-twin diff old/model.xlsx model.xlsx                # fails if a formula became a number, was overwritten or deleted
excel-twin diff deliverables/*.xlsx --git                # the same, against the last commit
```

### Before every commit, with pre-commit

```yaml
# .pre-commit-config.yaml
- repo: https://github.com/D0M3N1C0X/excel-twin
  rev: v0.9.0
  hooks:
    - id: excel-twin-diff      # refuses a commit in which a workbook lost a formula
    - id: excel-twin-lint      # refuses a commit in which a workbook shows a likely mistake
```

### On every push, as a GitHub Action

For any workbook in the repository, with nothing to prepare:

```yaml
- uses: D0M3N1C0X/excel-twin@v0.9.0
  with:
    workbooks: "**/*.xlsx"
    mode: lint
    lint-fails: "false"          # optional: report the likely mistakes without failing the job
```

Each likely mistake becomes an annotation on the run, with the formula the cell should probably hold.

For workbooks with a Reconciliation sheet:

```yaml
- uses: D0M3N1C0X/excel-twin@v0.9.0
  with:
    workbooks: deliverables/*.xlsx
    min-coverage: "0.9"          # optional
```

This recalculates each workbook with LibreOffice (or `engine: formulas`, no install), fails the job on a mismatch or a
formula error, and writes the result to the job summary. `mode: both` does the two together. Inputs: `workbooks`,
`mode`, `lint-fails`, `sheet`, `yes`, `item-col`, `engine`,
`min-coverage`, `python-version` ([action.yml](action.yml)).

## Used in

[pay-transparency-readiness-kit](https://github.com/D0M3N1C0X/pay-transparency-readiness-kit) ·
[workforce-cost-model](https://github.com/D0M3N1C0X/workforce-cost-model) ·
[equal-value-pay-ranges](https://github.com/D0M3N1C0X/equal-value-pay-ranges) ·
[controlli-cedolini](https://github.com/D0M3N1C0X/controlli-cedolini) ·
[vimeo-growth-case](https://github.com/D0M3N1C0X/vimeo-growth-case) ·
[ai-act-hr-readiness-kit](https://github.com/D0M3N1C0X/ai-act-hr-readiness-kit) ·
[hr-people-analytics](https://github.com/D0M3N1C0X/hr-people-analytics) ·
[engagement-survey-analytics](https://github.com/D0M3N1C0X/engagement-survey-analytics) ·
[strategic-workforce-plan](https://github.com/D0M3N1C0X/strategic-workforce-plan) ·
[recruiting-funnel-analytics](https://github.com/D0M3N1C0X/recruiting-funnel-analytics) ·
[job-architecture-and-levelling](https://github.com/D0M3N1C0X/job-architecture-and-levelling)

## Development

```bash
pip install -e ".[test,lint]"
pytest --cov       # coverage is also reported in each CI run
ruff check .       # style and likely bugs
mypy               # strict types; the package ships a py.typed marker
node tests/js/check_engine.mjs   # the browser demo's engine against the Python package
```

The demo in `web/` runs the same check and coverage in the page (`web/engine.js`, `web/book.js`, `web/follow.js`,
`web/explain.js`, no library, nothing uploaded), in a worker so the page stays responsive. CI replays vectors written by
`tests/js_vectors.py` and `tests/guide_vectors.py`, and the cases in `tests/fixtures/follow/`, so the two cannot drift. `study/` holds the
planted-error study: `python study/run.py` (LibreOffice, about an hour) and `python study/report.py`.

Both engines were run on 6,959 .xlsx and .xlsm files: the test suites of open-source spreadsheet libraries (XlsxWriter,
calamine, excelize, formulas, pycel, xlcalculator) and three public collections of workbooks (Finch, GDPval,
SpreadsheetBench). Python reads 6,953 of them and says why it refuses the other six; in every file both can read, Python
and the page find the same formulas, the same cells read by them and the same mistakes, and write the same guide. A generated sheet of a million
rows and two million formulas opens too, in a little over a minute. The shapes that once broke a reader are rebuilt in
`tests/fixtures/odd/` (by `make.py`, no third-party file copied) and tested in both languages.

## Limits

- `formulas` is slow on large workbooks: use it on samples locally and LibreOffice on the full file in CI.
- Dynamic-array functions are not supported by `formulas`; the repositories above avoid them on purpose.
- A reconciliation checks consistency, not correctness: if the model and the workbook share a wrong assumption, both
  agree and the check passes.
- A suggested fix assumes the block is right and the cell is wrong. When the cell is the one that is right (a
  deliberate exception), the fix is wrong: read it as a question, never apply it blindly.
- The guide can only use the labels in the file: a sheet without clear headings gets a less clear guide. It says what the
  formulas do, not whether they should, and does not read charts, macros or pivot tables.
- Password-protected workbooks, the old .xls format and damaged files are refused with the reason and what to do, never
  read as empty.
- `OFFSET` and `INDIRECT` are followed from the values last saved, through simple arithmetic, `MATCH`, `COUNTA` and the
  like. When that is not enough, `coverage` names the formulas it could not follow to the end.

<!-- portfolio-map:start · generated from d0m3n1c0x.github.io/map/portfolio.json by tools/map.py; edit there, not here -->
## Part of one system

<a href="https://d0m3n1c0x.github.io/map/#map-excel-twin"><picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://d0m3n1c0x.github.io/map/img/excel-twin-dark.svg">
  <img alt="Map of the portfolio with excel-twin highlighted: takes from nothing, it is a starting point; gives to hr-people-analytics, engagement-survey-analytics, pay-transparency-readiness-kit, equal-value-pay-ranges, controlli-cedolini, ai-act-hr-readiness-kit, workforce-cost-model, strategic-workforce-plan, recruiting-funnel-analytics, vimeo-growth-case, job-architecture-and-levelling." src="https://d0m3n1c0x.github.io/map/img/excel-twin-light.svg" width="100%">
</picture></a>

**On its own:** A small typed library that proves a spreadsheet's live formulas reproduce a Python model: LibreOffice recalculation, Excel-exact rounding, byte-stable files.
**In the system:** The engine under the portfolio: every repository with an Excel model checks it with excel-twin in CI.

| | |
|---|---|
| **Takes from** | nothing: it is a starting point |
| **Gives to** | [hr-people-analytics](https://github.com/D0M3N1C0X/hr-people-analytics) · [engagement-survey-analytics](https://github.com/D0M3N1C0X/engagement-survey-analytics) · [pay-transparency-readiness-kit](https://github.com/D0M3N1C0X/pay-transparency-readiness-kit) · [equal-value-pay-ranges](https://github.com/D0M3N1C0X/equal-value-pay-ranges) · [controlli-cedolini](https://github.com/D0M3N1C0X/controlli-cedolini) · [ai-act-hr-readiness-kit](https://github.com/D0M3N1C0X/ai-act-hr-readiness-kit) · [workforce-cost-model](https://github.com/D0M3N1C0X/workforce-cost-model) · [strategic-workforce-plan](https://github.com/D0M3N1C0X/strategic-workforce-plan) · [recruiting-funnel-analytics](https://github.com/D0M3N1C0X/recruiting-funnel-analytics) · [vimeo-growth-case](https://github.com/D0M3N1C0X/vimeo-growth-case) · [job-architecture-and-levelling](https://github.com/D0M3N1C0X/job-architecture-and-levelling) |

[See the whole map →](https://d0m3n1c0x.github.io/map/) · every arrow checked against the code
<!-- portfolio-map:end -->

## About

Built by **Domenico Perroni**: HR advisory for the Italian market, people analytics and reward, based in Kraków,
with an AI coding assistant; the design, the tests and the bug hunt are mine.
[GitHub](https://github.com/D0M3N1C0X) · [LinkedIn](https://www.linkedin.com/in/domenico-perroni) · [Portfolio](https://d0m3n1c0x.github.io/)

MIT licensed.
