"""
The fourth part of the study: `excel-twin lint` on workbooks other people made. No error is planted here, so there is
no right answer to score against; the question is how much the lint says about ordinary workbooks, and what about.

Three public collections, each pinned to a revision, one copy of each file (same md5 = same file):

- Finch (Dong et al., 2025, arXiv:2512.13168, CC BY 3.0): the source files of finance and accounting tasks, most of
  them from the Enron and EUSES corpora, others from investment firms, the World Bank and government agencies;
- GDPval (OpenAI): the reference workbooks that professionals attached to their tasks;
- SpreadsheetBench (Ma et al., 2024, CC BY-SA 4.0): workbooks people posted on Excel forums with a question. Each
  question has three variants of its file; the first is used.

The workbooks are not in this repository. Results: study/results/field.csv, one row per finding other than a formula
error (where it is and what kind, not what the workbook holds), and study/results/field.json, the counts.

    python study/field.py /tmp/field       # downloads about 2 GB the first time, then a minute or two on four cores
"""
import csv
import hashlib
import json
import re
import sys
import tarfile
import urllib.parse
import urllib.request
import warnings
from collections import Counter
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "src"))

from excel_twin import lint, workbook  # noqa: E402

HUB = "https://huggingface.co"
FINCH = ("FinWorkBench/Finch", "530700c28f7eb68a66c7753d7857c5be80ca274d")
GDPVAL = ("openai/gdpval", "11e7900cdcac61bc4daf59e65feb238acda98fbf")
BENCH = ("KAKA22/SpreadsheetBench", "ab0b742b0fc95b946f212d80ac7771b5531272e4")
ARCHIVE = "spreadsheetbench_912_v0.1.tar.gz"
KINDS = ("inconsistent", "pasted", "short_total")
#: the neighbour's formula with a small number added at the end: a figure nudged by hand until it adds up
PLUG = re.compile(r"\s*[+-]\s*\d*\.?\d+$")


def get(url: str) -> bytes:
    with urllib.request.urlopen(url, timeout=300) as r:  # noqa: S310
        return bytes(r.read())


def download(root: Path) -> None:
    for (repo, sha), wanted in ((FINCH, re.compile(r"files/.*_src_.*\.xls[xm]$")),
                                (GDPVAL, re.compile(r"reference_files/.*\.xls[xm]$"))):
        folder = root / repo.split("/")[1]
        folder.mkdir(parents=True, exist_ok=True)
        names = [f["rfilename"] for f in json.loads(get(f"{HUB}/api/datasets/{repo}/revision/{sha}"))["siblings"]]

        def one(name: str, repo: str = repo, sha: str = sha, folder: Path = folder) -> None:
            out = folder / name.replace("/", "__")
            if not out.exists():
                out.write_bytes(get(f"{HUB}/datasets/{repo}/resolve/{sha}/{urllib.parse.quote(name)}"))
        with ThreadPoolExecutor(6) as pool:
            list(pool.map(one, [n for n in names if wanted.match(n)]))
    folder = root / "SpreadsheetBench"
    if not folder.exists():
        tar = root / ARCHIVE
        tar.write_bytes(get(f"{HUB}/datasets/{BENCH[0]}/resolve/{BENCH[1]}/{ARCHIVE}"))
        with tarfile.open(tar) as t:
            t.extractall(folder, filter="data")


def look(path: Path) -> dict:
    warnings.filterwarnings("ignore")
    book = workbook.read(path)
    formulas, names, found = book.formulas, book.titles, lint.lint_book(book)
    rows = [{"sheet": names.get(f.sheet, f.sheet), "cell": f.cell, "kind": f.kind,
             "plug": f.kind == "inconsistent" and PLUG.sub("", formulas[f.sheet, f.cell]) == f.fix}
            for f in found.mistakes if f.kind != "error"]
    errors = found.of("error")
    return {"formulas": len(formulas), "rows": rows, "errors": len(errors),
            "error_cells": sum(1 + len(f.copies) for f in errors) + found.inherited}


def main(root: Path) -> int:
    download(root)
    groups = {"Finch": sorted((root / "Finch").glob("*")), "GDPval": sorted((root / "gdpval").glob("*")),
              "SpreadsheetBench": sorted((root / "SpreadsheetBench").glob("*/spreadsheet/*/1_*_input.xlsx"))}
    seen: set[str] = set()
    files = []
    for name, paths in groups.items():
        for p in paths:
            digest = hashlib.md5(p.read_bytes()).hexdigest()  # noqa: S324
            if digest not in seen:
                seen.add(digest)
                files.append((name, p))
    files.sort(key=lambda x: -x[1].stat().st_size)
    with ProcessPoolExecutor(4) as pool:
        looks = list(pool.map(look, [p for _, p in files]))
    rows, sets = [], []
    for name in groups:
        mine = [(p, x) for (n, p), x in zip(files, looks, strict=True) if n == name]
        with_formulas = [x for _, x in mine if x["formulas"]]
        sets.append({"set": name, "files": len(mine), "with_formulas": len(with_formulas),
                     "formulas": sum(x["formulas"] for x in with_formulas),
                     "books_flagged": sum(bool(x["rows"]) for x in with_formulas),
                     "books_with_errors": sum(bool(x["errors"]) for x in with_formulas),
                     "errors": sum(x["errors"] for x in with_formulas),
                     "error_cells": sum(x["error_cells"] for x in with_formulas),
                     **{k: sum(r["kind"] == k for x in with_formulas for r in x["rows"]) for k in KINDS}})
        rows += [{"set": name, "workbook": p.name, **r} for p, x in sorted(mine, key=lambda y: y[0].name)
                 for r in x["rows"]]
    distinct = {(r["set"], r["sheet"], r["cell"], r["kind"]): r for r in rows}
    out = {"sets": sets, "cells": len(rows), "distinct": len(distinct), "plugs": sum(r["plug"] for r in
           distinct.values()), "distinct_kinds": Counter(r["kind"] for r in distinct.values())}
    with (HERE / "results" / "field.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    (HERE / "results" / "field.json").write_text(json.dumps(out, indent=1) + "\n", encoding="utf-8")
    print(json.dumps(out, indent=1))
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    sys.exit(main(Path(sys.argv[1])))
