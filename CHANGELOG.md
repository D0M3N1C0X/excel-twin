# Changelog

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
