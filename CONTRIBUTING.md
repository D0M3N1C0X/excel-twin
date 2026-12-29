# Contributing

Thank you for looking. excel-twin is small on purpose: it checks that an Excel workbook's live formulas reproduce
the Python model behind it, and says plainly what it did not check. Contributions that keep it that way are welcome.

## Good first contributions

- **A workbook it gets wrong.** A file where `check` or `coverage` reports something false is the most useful thing
  you can send. Open an issue with the smallest workbook that shows it (no real data: build a toy copy).
- **A reference it does not follow.** `coverage` reads cell and range references with one regular expression, shared
  with the browser demo. `INDIRECT` and `OFFSET` are not followed yet, nor a name defined through another name.
- **Another spreadsheet engine.** Recalculation uses LibreOffice or the pure-Python `formulas` package. A third engine
  belongs in `evaluate.py` or `recalc.py` behind the same `Values` mapping.

## Set up

```bash
git clone https://github.com/D0M3N1C0X/excel-twin && cd excel-twin
python -m venv .venv && . .venv/bin/activate
pip install -e ".[test,lint,formulas]"
pytest                             # a few seconds; tests that need LibreOffice skip without it
ruff check . && mypy               # style and strict types
node tests/js/check_engine.mjs     # the browser engine against the Python package (Node 22)
```

To work on the demo, serve `web/` (`python -m http.server -d web`) and open it; `excel-twin example web/examples/x.xlsx`
gives it a workbook. `node tools/record_demo.cjs CABIN.woff2` records the video again after a change to the page.

## Rules the code keeps

1. **Python and the browser agree.** `web/engine.js` mirrors `coverage.py` and `reconcile.py`. If you change one,
   run the Node check; the vectors in `tests/fixtures/js_vectors.json` are regenerated with
   `python tests/js_vectors.py` (needs LibreOffice and the study's workbooks, fetched by `python study/run.py`). The
   guide is the same: `web/explain.js` and `web/words.js` mirror `explain.py` and `words.py`, `web/words.json` is a copy
   of the package's, and `python tests/guide_vectors.py` regenerates the vectors.
2. **No new runtime dependency** without a reason that survives "can this be forty lines of standard library?".
   `openpyxl` is the only one; `formulas` is optional.
3. **Typed and tested.** Strict mypy, a test for every behaviour change, and a CHANGELOG line.
4. **Consistency, not correctness.** Wording in the README, the demo and the CLI never claims a passing check means
   the numbers are right.
5. **The study is pinned.** `study/` measures the check on fixed workbooks with a fixed seed. Do not re-run it with a
   new seed to improve a number; a change to the method gets a new run and a note in `study/REPORT.md`.

## Pull requests

Keep each one to one change, say what it fixes and how you checked it, and make sure CI is green. By contributing
you agree your work is released under the [MIT licence](LICENSE) and that you follow the
[code of conduct](CODE_OF_CONDUCT.md).
