"""
The second half of the study: what `excel-twin diff` sees of the same 540 planted errors.

Each error from study/results/mutants.csv is planted again, this time in the recalculated baseline (the file an
analyst would open, with every formula's last result saved), and the copy is compared with that baseline. A value
pasted over a formula is pasted as the result the formula showed, as Excel's "paste values" does. Needs the
baselines that study/run.py leaves in study/.cache/NN/base/; no LibreOffice.

    python study/diff_run.py          # a few minutes on four cores; writes study/results/diff.csv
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

from excel_twin import diff, mutate  # noqa: E402
from excel_twin.diff import Cell  # noqa: E402

CACHE = HERE / ".cache"
WORK = CACHE / "diff"


@cache
def baseline(i: int) -> tuple[Path, dict[tuple[str, str], Cell], dict[str, str]]:
    book = books()[i]
    path = CACHE / f"{i:02d}" / "base" / book.file
    cells = diff.read(path)
    names = {s.upper(): s for s, _ in cells}
    return path, cells, names


def one(job: tuple[int, dict]) -> dict:
    i, m = job
    path, before, names = baseline(i)
    sheet = names[m["sheet"]]
    if m["kind"] == "pasted_value":
        new: object = before[(sheet, m["cell"])].shown       # paste values: the result the formula showed
    else:
        new = m["after"]
    copy = WORK / f"{i:02d}-{m['id']}.xlsx"
    mutate.plant(path, copy, sheet, m["cell"], new)
    d = diff.compare(before, diff.read(copy))
    copy.unlink()
    kinds = sorted({c.kind for c in d.changes})
    return {"workbook": m["workbook"], "id": m["id"], "kind": m["kind"], "flagged": not d.ok,
            "diff_kinds": " ".join(kinds), "changes": len(d.changes),
            "only_that_cell": [(c.sheet, c.cell) for c in d.changes] == [(sheet, m["cell"])]}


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
    out = HERE / "results" / "diff.csv"
    with out.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    flagged = sum(r["flagged"] for r in rows)
    print(f"{len(rows)} planted, {flagged} flagged as a lost formula -> {out.relative_to(HERE.parent)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
