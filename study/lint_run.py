"""
The third part of the study: what `excel-twin lint` sees of the same 540 planted errors, with no Reconciliation sheet
and no earlier version to compare with.

Each error from study/results/mutants.csv is planted in the recalculated baseline (study/.cache/NN/base/, left by
study/run.py), as study/diff_run.py plants it, and the copy is linted. The copy is made in memory, which is what
lint_file reads from the file mutate.plant writes; the script checks that on one error per workbook. An error counts
as flagged when the copy has a likely mistake at the planted cell that the baseline does not have. The baselines
are linted too: every likely mistake there is a false alarm, since the eleven workbooks reconcile. No LibreOffice.

    python study/lint_run.py          # a few minutes on four cores; writes study/results/lint.csv and lint_books.csv
"""
import csv
import sys
from concurrent.futures import ProcessPoolExecutor
from functools import cache
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent / "src"))

from run import books  # noqa: E402

from excel_twin import diff, lint, mutate  # noqa: E402
from excel_twin.coverage import formulas_from_file  # noqa: E402
from excel_twin.evaluate import values_from_saved  # noqa: E402

CACHE = HERE / ".cache"
WORK = CACHE / "lint"


@cache
def baseline(i: int) -> tuple[Path, dict, dict, dict[str, str], set[tuple[str, str, str]]]:
    path = CACHE / f"{i:02d}" / "base" / books()[i].file
    formulas = formulas_from_file(path)
    values = values_from_saved(path)
    names = {s.upper(): s for s, _ in diff.read(path)}
    found = {(f.sheet, f.cell, f.kind) for f in lint.lint(formulas, values).mistakes}
    return path, formulas, values, names, found


def planted(i: int, m: dict) -> tuple[dict, dict]:
    """The formulas and saved values of the baseline with the error planted, as lint_file reads them from the copy
    mutate.plant writes: that cell's formula replaced and its cached value dropped, or the value it showed pasted."""
    _, formulas, values, _, _ = baseline(i)
    key = (m["sheet"], m["cell"])
    f, v = dict(formulas), dict(values)
    if m["kind"] == "pasted_value":
        del f[key]
    else:
        f[key] = m["after"]
        v.pop(key, None)
    return f, v


def one(job: tuple[int, dict]) -> dict:
    i, m = job
    _, _, _, _, before = baseline(i)
    after = lint.lint(*planted(i, m))
    here = [f for f in after.mistakes if (f.sheet, f.cell) == (m["sheet"], m["cell"])
            and (f.sheet, f.cell, f.kind) not in before]
    return {"workbook": m["workbook"], "id": m["id"], "kind": m["kind"], "flagged": bool(here),
            "lint_kinds": " ".join(sorted({f.kind for f in here})), "caught_by_check": m["caught"]}


def same_as_the_file(i: int, m: dict) -> bool:
    """For one error per workbook, the in-memory copy gives what lint_file gives on the planted file."""
    path, _, values, names, _ = baseline(i)
    sheet = names[m["sheet"]]
    new = values[(m["sheet"], m["cell"])] if m["kind"] == "pasted_value" else m["after"]
    copy = WORK / f"{i:02d}-{m['id']}.xlsx"
    mutate.plant(path, copy, sheet, m["cell"], new)
    from_file = lint.lint_file(copy).findings
    copy.unlink()
    return from_file == lint.lint(*planted(i, m)).findings


def main() -> int:
    repos = {b.repo: i for i, b in enumerate(books())}
    with (HERE / "results" / "mutants.csv").open(encoding="utf-8") as f:
        jobs = [(repos[m["workbook"]], m) for m in csv.DictReader(f)]
    missing = [b.file for i, b in enumerate(books()) if not (CACHE / f"{i:02d}" / "base" / b.file).exists()]
    if missing:
        raise SystemExit(f"run study/run.py first: no baseline for {', '.join(missing)}")
    WORK.mkdir(parents=True, exist_ok=True)
    jobs.sort(key=lambda j: j[0])                            # one worker reads each baseline once, mostly
    with ProcessPoolExecutor(4) as pool:
        rows = list(pool.map(one, jobs, chunksize=8))
        firsts = {i: m for i, m in reversed(jobs)}
        checked = list(pool.map(same_as_the_file, firsts.keys(), firsts.values()))
    if not all(checked):
        raise SystemExit("the in-memory copy and the planted file disagree: report this as a bug")
    out = HERE / "results" / "lint.csv"
    with out.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    book_rows = []
    for i, b in enumerate(books()):
        _, formulas, values, _, _ = baseline(i)
        result = lint.lint(formulas, values)
        book_rows.append({"workbook": b.repo, "formulas": result.formulas, **result.counts()})
    with (HERE / "results" / "lint_books.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(book_rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(book_rows)
    flagged = sum(r["flagged"] for r in rows)
    alarms = sum(sum(r[k] for k in lint.MISTAKES) for r in book_rows)
    print(f"{len(rows)} planted, {flagged} flagged; {alarms} likely mistakes in the eleven baselines -> "
          f"{out.relative_to(HERE.parent)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
