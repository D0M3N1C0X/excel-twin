"""
What a reconciliation sees: known errors planted in the portfolio's eleven workbooks.

For each workbook in study/workbooks.json the study
  1. downloads the file at its pinned commit and checks its sha256,
  2. recalculates it with LibreOffice (the baseline: every reconciliation row must match),
  3. measures which formulas the Reconciliation sheet reaches (excel_twin.coverage),
  4. plants one error per copy, seven kinds, the same number of each kind per workbook, on a sheet drawn at random
     and then a formula cell drawn at random on it,
  5. recalculates every copy and records two things: the truth (did any value outside the Reconciliation sheet
     change?) and the check (did excel-twin fail?).

The seed is fixed in this file and was set before the first run. Results go to study/results/; study/report.py
turns them into study/REPORT.md and the demo's data. A full run takes about an hour on four cores.

    python study/run.py                      # download from GitHub
    python study/run.py --clones ~/src       # or read the files from local clones (git show)
"""
import argparse
import csv
import hashlib
import json
import random
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path

import excel_twin as et
from excel_twin import coverage as cov
from excel_twin import mutate
from excel_twin.recalc import recalc_many

HERE = Path(__file__).resolve().parent
SEED = 20261217          # set on 17 December 2026, before any mutant was run
PER_KIND = 8             # mutants of each kind in each workbook
TOLERANCE = 1e-9         # the reconciliation's own: a change smaller than this is not a change


@dataclass(frozen=True)
class Book:
    repo: str
    commit: str
    path: str
    sha256: str
    sheet: str = "Reconciliation"
    yes: str = "Yes"
    item_col: str = "B"

    @property
    def layout(self) -> et.Layout:
        return et.Layout(sheet=self.sheet, yes=self.yes, item_col=self.item_col)

    @property
    def file(self) -> str:
        return Path(self.path).name


def books() -> list[Book]:
    data = json.loads((HERE / "workbooks.json").read_text(encoding="utf-8"))
    return [Book(**b) for b in data["workbooks"]]


def download(url: str, tries: int = 4) -> bytes:
    """The bytes at ``url``, asked again after a pause when the server is busy (a 5xx) or the connection drops."""
    for wait in range(tries):
        try:
            with urllib.request.urlopen(url, timeout=120) as r:  # noqa: S310 - a fixed https host
                return bytes(r.read())
        except OSError as e:                     # HTTPError and URLError are both one
            if wait == tries - 1 or (isinstance(e, urllib.error.HTTPError) and e.code < 500):
                raise
            time.sleep(5 * 2**wait)
    raise AssertionError("not reached")


def fetch(book: Book, cache: Path, clones: Path | None) -> Path:
    target = cache / "source" / book.file
    if not target.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        if clones:
            data = subprocess.check_output(["git", "-C", str(clones / book.repo), "show", f"{book.commit}:{book.path}"])
        else:
            url = f"https://raw.githubusercontent.com/D0M3N1C0X/{book.repo}/{book.commit}/{book.path}"
            data = download(url)
        target.write_bytes(data)
    if hashlib.sha256(target.read_bytes()).hexdigest() != book.sha256:
        raise SystemExit(f"{book.repo}: {book.file} does not match its sha256 in workbooks.json")
    return target


def changed(base: dict, new: dict, skip: str) -> int:
    """Cells outside the Reconciliation sheet whose value differs from the baseline."""
    n = 0
    for key in base.keys() | new.keys():
        if key[0] == skip:
            continue
        a, b = base.get(key), new.get(key)
        if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
            if abs(a - b) > TOLERANCE * max(1, abs(a)):
                n += 1
        elif a != b and not (a in (None, "") and b in (None, "")):
            n += 1
    return n


def plan(book: Book, formulas: dict, base: dict, rng: random.Random) -> list[dict]:
    """The mutants of one workbook: kind by kind, a random sheet, then a random formula cell on it that the kind
    can change. Cells are not reused within a kind."""
    rec = book.sheet.upper()
    by_sheet: dict[str, list[str]] = {}
    for (sheet, ref) in sorted(formulas):
        if sheet != rec:
            by_sheet.setdefault(sheet, []).append(ref)
    out = []
    for kind in mutate.KINDS:
        used: set[tuple[str, str]] = set()
        sheets = sorted(by_sheet)
        while len([m for m in out if m["kind"] == kind]) < PER_KIND and sheets:
            sheet = rng.choice(sheets)
            refs = by_sheet[sheet]
            new = None
            for _ in range(60):
                ref = rng.choice(refs)
                if (sheet, ref) in used:
                    continue
                if kind == mutate.PASTED_VALUE:
                    new = base.get((sheet, ref))
                    new = "" if new is None else new
                else:
                    new = mutate.OPERATORS[kind](formulas[(sheet, ref)], rng)
                if new is not None:
                    break
            if new is None:
                sheets.remove(sheet)        # nothing on this sheet that this kind can change
                continue
            used.add((sheet, ref))
            out.append({"kind": kind, "sheet": sheet, "cell": ref, "before": formulas[(sheet, ref)], "after": new})
    return out


def run_book(i: int, book: Book, source: Path, cache: Path, seed: int) -> tuple[list[dict], list[dict], dict]:
    work = cache / f"{i:02d}"
    shutil.rmtree(work, ignore_errors=True)
    base_path = recalc_many([source], work / "base")[0]
    base = et.values_from_saved(base_path)
    baseline = et.check(base, layout=book.layout)
    if not baseline.ok:
        raise SystemExit(f"{book.repo}: the unchanged workbook does not reconcile")
    formulas = cov.formulas_from_file(source)
    c = cov.coverage(formulas, book.layout)
    rng = random.Random(f"{seed}:{book.repo}")
    mutants = plan(book, formulas, base, rng)
    files = []
    for n, m in enumerate(mutants):
        p = work / "planted" / f"{n:03d}-{book.file}"
        sheet_name = next(s for s in _sheet_names(source) if s.upper() == m["sheet"])
        mutate.plant(source, p, sheet_name, m["cell"], m["after"])
        files.append(p)
    rows = []
    for start in range(0, len(files), 14):            # one LibreOffice session for fourteen copies
        batch = files[start:start + 14]
        for n, out in enumerate(recalc_many(batch, work / "calc"), start=start):
            values = et.values_from_saved(out)
            report = et.check(values, layout=book.layout)
            if report.checks != baseline.checks:
                raise SystemExit(f"{book.repo}: copy {n} lost reconciliation rows; LibreOffice did not calculate it")
            m = mutants[n]
            rows.append({
                "workbook": book.repo, "id": n, "kind": m["kind"], "sheet": m["sheet"], "cell": m["cell"],
                "covered": (m["sheet"], m["cell"]) in c.covered,
                "cells_changed": changed(base, values, book.sheet.upper()),
                "caught": not report.ok,
                "mismatches": len(report.mismatches), "formula_errors": len(report.formula_errors),
                "before": m["before"], "after": m["after"] if isinstance(m["after"], str) else repr(m["after"]),
            })
            out.unlink()
            batch[n - start].unlink()
    sheets = [{"workbook": book.repo, "sheet": s, "covered": a, "formulas": b} for s, (a, b) in c.by_sheet.items()]
    head = {"workbook": book.repo, "checks": baseline.checks, "formulas": c.formulas, "covered": len(c.covered)}
    print(f"{book.repo}: {sum(r['caught'] for r in rows)} of {len(rows)} caught", flush=True)
    return rows, sheets, head


def _sheet_names(path: Path) -> list[str]:
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    return names


def write_csv(path: Path, rows: list[dict]) -> None:
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(rows)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--clones", type=Path, help="read the workbooks from local clones instead of GitHub")
    ap.add_argument("--cache", type=Path, default=HERE / ".cache")
    ap.add_argument("--out", type=Path, default=HERE / "results")
    ap.add_argument("--workers", type=int, default=3)
    ap.add_argument("--only", help="one repository, for a quick try")
    a = ap.parse_args(argv)
    todo = [(i, b) for i, b in enumerate(books()) if not a.only or b.repo == a.only]
    sources = {i: fetch(b, a.cache, a.clones) for i, b in todo}
    # the largest files first, so no long workbook starts last; the results keep the order of workbooks.json
    order = sorted(todo, key=lambda t: -sources[t[0]].stat().st_size)
    with ThreadPoolExecutor(a.workers) as pool:
        futures = {t[0]: pool.submit(run_book, t[0], t[1], sources[t[0]], a.cache, SEED) for t in order}
        done = [futures[i].result() for i, _ in todo]
    a.out.mkdir(parents=True, exist_ok=True)
    new = {"mutants.csv": [r for rows, _, _ in done for r in rows],
           "coverage.csv": [s for _, sheets, _ in done for s in sheets],
           "workbooks.csv": [h for _, _, h in done]}
    for name, rows in new.items():
        if a.only and (a.out / name).exists():
            # one workbook again: its rows replace its old ones, in the place they had (the plan is the same, since
            # each workbook draws from its own generator seeded with the study's seed and its name)
            with (a.out / name).open(encoding="utf-8") as f:
                old = list(csv.DictReader(f))
            first = next((i for i, r in enumerate(old) if r["workbook"] == a.only), len(old))
            rows = [r for r in old[:first] if r["workbook"] != a.only] + rows \
                + [r for r in old[first:] if r["workbook"] != a.only]
        write_csv(a.out / name, rows)
    (a.out / "run.json").write_text(json.dumps({"seed": SEED, "per_kind": PER_KIND, "tolerance": TOLERANCE,
                                                "python": sys.version.split()[0],
                                                "libreoffice": _libreoffice()}, indent=2) + "\n")
    return 0


def _libreoffice() -> str:
    exe = shutil.which("soffice") or "soffice"
    try:
        return subprocess.check_output([exe, "--version"], text=True, timeout=60).strip()
    except (OSError, subprocess.SubprocessError):  # pragma: no cover
        return "unknown"


if __name__ == "__main__":
    sys.exit(main())
