# Changelog

## 0.9.0 — 2026-12-29

A guide to any workbook in plain words, for whoever receives a file somebody else built.

- `excel-twin explain model.xlsx` writes what the workbook starts from (each typed number, and how many formulas depend
  on it), each calculation once in words however many cells it was copied to, the results nothing else reads, and which
  sheet reads which. Markdown by default, one HTML page with `--html`, in English or Italian. Fixed rules, no AI.
- The demo shows the same guide under the map, with a drawing of how the sheets are linked, and downloads it.
- A lookup that takes the nearest value (`VLOOKUP` without `FALSE`, `MATCH` without `0`) is worded as such.
- Python and the page write the same guide on every one of the 6,953 public workbooks both can read.
- The page reads dates as dates (cell styles, the 1904 calendar, ISO cells).
- Fixed: the sales plan of `excel-twin example --plan` had lost its row of headings. The three slips have not moved.

## 0.8.0 — 2026-12-28

A new engine under the same commands, tried on 6,959 public workbooks in Python and in the page.

- Workbooks are read in one streaming pass (`excel_twin.workbook`) instead of twice through openpyxl. Reading and
  linting all the files takes about a fifth of the time it took, with the same formulas, values and findings but for
  the corrections below. Eleven files that were refused now open: Strict Open XML, packages with the workbook outside
  `xl/`, backslashes in part names.
- `coverage` follows what a formula reads through table columns (`Sales[Amount]`, `[@Price]`), names built on other
  names, runs of sheets (`Jan:Mar!B3`), the cells an array formula fills, and `OFFSET` and `INDIRECT` worked out from the
  saved values (`excel_twin.follow`). Formulas it cannot follow to the end are listed (`Coverage.unfollowed`) instead of
  passed over. `coverage_of_file(path)` does it all from a path.
- The lint traces an error through the same names and tables, so a cell in error only because of what it reads is no
  longer listed as a mistake of its own.
- The demo reads and analyses workbooks in a worker: on a workbook of 268,000 formulas the page used to freeze for over
  three seconds, now for less than half a second. It also opens ZIP64 archives and very long sheets.
- Fixed: a table column called `Q1` and a cell of another workbook (`[1]Data!B3`) were read as cells of this one.
- Fixed: a copied formula that would point outside the sheet is `#REF!`, as in Excel.
- Changed: `lint(..., book=)` and `coverage(..., book=)` take the workbook read by `workbook.read`. In the page,
  `readBook(...).names` holds the names' text; `namesOf(book)` gives their cells.
- Excel 4 macro sheets and chart sheets are handled as Excel lists them; a DTD in a part is refused.
- The study's downloads are asked again when the server is busy.

## 0.7.0 — 2026-12-24

- The lint was tried on 1,154 workbooks other people made (`study/field.py`; public collections, not copied here) and
  changed for what was plainly intended: a running series (dates, counters) may restart anywhere, arithmetic on typed
  numbers is not a pattern, a form that comes back four times in its line is a pattern of its own, and a formula
  holding `#REF!` is an error, not a neighbour to follow. On the study's 540 planted errors the results are the same.
- Formula errors are grouped: one formula copied down a column with the same error is one mistake with its `copies`,
  and cells in error only because a cell they read is are counted (`Lint.inherited`) instead of listed.
- The GitHub Action has a `mode`: `lint` finds the likely mistakes in any workbook, with annotations and a summary and
  without LibreOffice; `check` stays the default; `both` runs the two. `lint-fails: "false"` reports without failing.
  From the command line, `excel-twin lint --github` prints the same annotations.
- An article on the study, with charts, at <https://d0m3n1c0x.github.io/excel-twin/study/>, written from
  `study/results/` like the report.
- `excel-twin example plan.xlsx --plan` writes a monthly sales plan with no Reconciliation sheet and three slips
  planted where a reviewer would not look (a formula copied from the wrong row, a month typed over its formula, a
  total one line short), plus a growth rate typed into one row. It is the first example in the demo, the one in the
  recording on the new front page, and a fixture (`tests/fixtures/lint/plan.xlsx`) the page and the package must
  report the same way.
- Fixed: a cell out of pattern both down its column and along its row was reported against the cell above in one run
  and the cell to the left in the next, because `lint` walked its lines in the order of a Python set. Columns now come
  first in both the package and the page, and the parity check compares the neighbour too (1,227 public workbooks
  and the 11 portfolio ones: the same on all).
- The numbers typed in formulas are now grouped along a row as well as down a column: a rate typed into twelve
  months is one note (`D14:N14 ... (and the cells to the right)`), not twelve.
- A front page at <https://d0m3n1c0x.github.io/excel-twin/>, with a 19-second recording of the demo; the demo moves to
  `/tool/` as before. The README opens with the same recording.

## 0.6.0 — 2026-12-24

- Every likely mistake now comes with the formula the cell should probably hold (`Finding.fix`): the formula of the
  cell above or to the left filled into this one, the way Excel fills it (`lint.shift`), or a short total with its
  range run on to the cell before it. A fix is offered only when it lands exactly on the pattern of the block. The
  demo shows it with a copy button.
- `excel-twin lint BOOK --html report.html [--lang it]` (`excel_twin.report`): the lint as one HTML file to send, with
  the mistakes and their fix, a map of each sheet and the numbers typed in formulas. It loads nothing from outside,
  works offline, prints, and opens in English or Italian. The demo downloads the same file: the template is shared
  (`src/excel_twin/report.html`, copied to `web/`) and CI checks that page and package write the same content.
- `excel-twin text BOOK` (`excel_twin.text`): a workbook as text, one line per cell, and `excel-twin text --setup` to
  make `git diff` use it, so a diff shows which cells changed instead of "Binary files differ".
- Checked on the 1,244 workbooks of the reader test of 0.4.1 and the eleven of the study: Python and the page agree on
  every finding and every fix of the 1,238 both read, and write the same report for 1,233 of them; in the other five
  a date cell has another colour on the map. That check found a page bug, fixed here: the report of a sheet with
  tens of thousands of cells overflowed the browser's call stack.


## 0.5.0 — 2026-12-23

- `excel-twin lint BOOK ...` (`excel_twin.lint`): the mistakes any workbook shows by itself, with no Reconciliation
  sheet and no earlier version. Every formula is read in relative form (R1C1), so a cell that breaks the pattern of
  its block stands out: a formula that differs from the copies above and below it (or left and right), a number
  typed between copies of one formula, a SUM that stops one or two cells before itself, and every formula error.
  Numbers typed inside formulas (`=B3*1.22`) are listed as notes with `--notes`, one line per copied block. Exit
  code 1 when there is a likely mistake; `--summary` writes Markdown. The first and last cell of a block,
  subtotals, ratios under the figures they compare and formulas copied across rather than down are left alone.
- A pre-commit hook, `excel-twin-lint`.
- Demo: any workbook now gets the same lint, in English and Italian, and a map of each sheet (one square per cell:
  formulas, numbers, text, likely mistakes, numbers typed in formulas) that can be downloaded as an image. The page
  reads the same findings as Python: checked in CI on 887 formulas and a sheet with one of each mistake
  (`tests/fixtures/lint/`), and locally on the 1,227 readable files of the reader test of 0.4.1.
- The study measures lint on the same 540 planted errors (`study/lint_run.py`): it flags 322 (60%), among them 25 of
  the 41 that changed a value and got past the reconciliation, and gives no false alarm in the 445,076 formulas of
  the eleven workbooks.

## 0.4.2 — 2026-12-23

A second reading of the whole package, looking for cases where it said "fine" and should not have. Fixed:

- `diff` passed when a whole sheet of formulas was deleted. Each of its formulas now counts as lost (`cleared`), in
  Python and in the page; a sheet that was only renamed still passes.
- `diff` answered "skipped" and exit code 0 when a file did not exist, or when `--git` named a revision git does not
  know, such as a branch not fetched in CI. Both now stop with the reason and exit code 2. A file with no earlier
  version is still skipped.
- The summary cell `Reconciliation` writes said "All N checks match" when a row held a formula error, although `check`
  failed. It now counts the rows that match.
- `coverage` read a reference to an accented sheet name without quotes (`=Qualità!B3`) as a cell of the current sheet,
  and did not follow whole rows (`SUM(3:5)`).
- A missing file gives one line and exit code 2 in every command, instead of a traceback.
- The page no longer says two versions are the same when a sheet was added or removed.
- Build metadata of 0.1.1 (`src/excel_twin.egg-info`) is no longer in the repository.

## 0.4.1 — 2026-12-23

Both readers were run on 1,244 .xlsx and .xlsm files from the test suites of six open-source spreadsheet libraries
(XlsxWriter, calamine, excelize, formulas, pycel, xlcalculator). Where openpyxl can read a file, Python and the page
now find the same formulas and the same values in every one. Fixed:

- Python hung on a sheet that declares the whole grid (`A1:XFD1048576`) as its dimension: rows are now read as they
  are, not padded to the declared size.
- Python took a text cell that starts with "=" (a typed "=" or "=SUM(1)" stored as text) for a formula.
- A file openpyxl cannot read gives one line with the reason and what to do, and exit code 2, instead of a traceback
  or an empty result: password-protected workbooks and the old .xls format, files that are not zip archives, Strict
  Open XML (which openpyxl reads as empty), packages that keep the workbook outside `xl/`, and damaged files.
  `excel_twin.UnreadableWorkbook` is the exception behind it.
- The page reads packages that find the workbook through `_rels/.rels`, part names in any case or with backslashes,
  a prefix on every element (`<x:c>`) or on the sheet's relationship id, rows and cells without an `r` attribute,
  ISO date cells, CDATA, CRLF line ends and phonetic runs in strings, and `_x005F_` escapes as openpyxl reads them.
  It says why a password-protected file cannot be read, in English and in Italian.
- The page's messages use the singular for one sheet, one formula, one check or one cell.
- `tests/fixtures/odd/` rebuilds each of these shapes (`make.py`, no third-party file copied); both test suites read
  them.

## 0.4.0 — 2026-12-22

- `excel-twin diff OLD NEW` and `excel-twin diff BOOK ... --git [REF]`: what changed between two versions of a
  workbook, cell by cell (`excel_twin.diff`). It fails when a formula was lost: a value pasted over it (named as such
  when the constant equals the result the formula last showed), a typed value or a deletion. Edited formulas and
  changed inputs are reported, not failed. `--summary` writes Markdown, `--all` lists every change.
- `Reconciliation.add_frame(frame, "Summary!B3")`: one row per cell of a pandas DataFrame written by `to_excel`
  at that corner (NaN skipped, NumPy scalars converted); `add` also accepts NumPy scalars. pandas stays optional.
- `coverage` follows defined names (`=Base*2`, names local to a sheet too), in Python and in the browser
  (`names_from_file`, `coverage(..., names=...)`); `excel-twin coverage` reads them from the file.
- A pre-commit hook, `excel-twin-diff`, refuses a commit in which a workbook lost a formula.
- Demo: a "Compare two versions" tab runs the same comparison in the page (`diffBooks` in `web/engine.js`, checked
  in CI against Python on `tests/fixtures/example_v2.xlsx`), with an example payroll whose total was pasted as a value.
- The study measures the comparison on the same 540 planted errors (`study/diff_run.py`): it fails all 88 pasted
  values, none of the 452 edited formulas, and names the changed cell in all 540 copies.

## 0.3.0 — 2026-12-22

- `Reconciliation` (`excel_twin.write`): build the sheet from Python, one `add("Sheet!B3", value)` per figure; it
  writes the live formulas, the difference and match columns, a summary cell and conditional formatting.
- `excel-twin example OUT [--break]`: a small payroll with its Reconciliation sheet, right or with one formula typed
  wrong, to see a pass and a failure in a minute.
- `check --recalc` recalculates with LibreOffice before checking; `check --summary FILE` appends the result as
  Markdown (`Report.markdown`), for a CI job summary.
- `coverage --min SHARE` fails when fewer formulas than that are reached.
- A GitHub Action (`uses: D0M3N1C0X/excel-twin@v0.3.0`): recalculate, check and report on every push. CI runs it on
  the example, both ways.
- Demo: a workbook without a Reconciliation sheet is still scanned for formula errors, with a start guide; the
  payroll example opens first.

## 0.2.0 — 2026-12-17

- `coverage`: which formulas the Reconciliation sheet reaches, following references back from every checked cell
  (cells, ranges, whole columns, other sheets, array formulas). `excel-twin coverage BOOK.xlsx` prints it by sheet.
- `mutate`: plants one known error in a copy of a workbook (seven kinds, from a range one row short to a value pasted
  over its formula), rewriting only that cell's XML, so a large workbook is not reloaded.
- `recalc_many`: recalculates many workbooks in one LibreOffice session.
- `study/`: the planted-error study on the portfolio's eleven workbooks, with its results and `study/REPORT.md`.
- `web/`: the browser demo, published at /tool/: the check and the coverage on a workbook the visitor opens, the
  study, and Excel's rounding. Its engine is checked in CI against vectors written by the Python package.

## 0.1.2 — 2026-10-23

- `excel_round` returns the value unchanged when it has more digits than can be rounded (`excel_round(1e20, 10)`
  raised before).
- Packaging: setuptools 77 or later (the licence is an SPDX string, PEP 639); classifiers for Python 3.12-3.14,
  status and audience.
- The release workflow runs the tests, checks that a tag matches the version and runs `twine check` before
  publishing.

## 0.1.1 — 2026-10-09

- `check` without `n_checks` now checks exactly the labelled rows of the Reconciliation sheet, so a blank
  row inside the sheet is skipped instead of being reported as a mismatch (and the last row checked). With
  `n_checks`, rows are still consecutive from `first_row`, so a missing row fails. New: `labelled_rows`.
- Typed: strict mypy in CI, a `py.typed` marker for users' type checkers, and a `Values` type alias.
- CI also runs ruff and measures coverage.

## 0.1.0 — 2026-10-08

First release, extracted from five analysis repositories that each carried their own copy:
reconciliation check with a configurable layout, pure-Python evaluation with Excel's ROUND,
LibreOffice recalculation, byte-stable Office files, and a command line.
