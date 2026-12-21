"""
    excel-twin check BOOK.xlsx [--formulas | --recalc] [--sheet NAME] [--item-col B] [--summary-cell B3] [--yes Yes]
                               [--summary FILE]
    excel-twin coverage BOOK.xlsx [--sheet NAME] [--min SHARE]
    excel-twin example OUT.xlsx [--break]
    excel-twin recalc BOOK.xlsx OUT_DIR
    excel-twin same-as-git FILE [FILE ...] [--ref HEAD]
"""
import argparse
import os
import sys
from pathlib import Path

from . import determinism, evaluate, reconcile


def main(argv: list[str] | None = None) -> int:
    os.environ.setdefault("TQDM_DISABLE", "1")  # `formulas` draws a progress bar that would bury the report
    ap = argparse.ArgumentParser(prog="excel-twin", description="Prove a workbook's formulas reproduce a Python model.")
    sub = ap.add_subparsers(dest="command", required=True)
    c = sub.add_parser("check", help="check the Reconciliation sheet and look for formula errors")
    c.add_argument("workbook", type=Path)
    how = c.add_mutually_exclusive_group()
    how.add_argument("--formulas", action="store_true", help="calculate in pure Python instead of reading saved values")
    how.add_argument("--recalc", action="store_true", help="recalculate a copy with LibreOffice first")
    c.add_argument("--summary", type=Path, help="append the result as Markdown to this file, e.g. $GITHUB_STEP_SUMMARY")
    for name, default in (("sheet", "Reconciliation"), ("item-col", "B"), ("summary-cell", "B3"), ("yes", "Yes")):
        c.add_argument(f"--{name}", default=default)
    c.add_argument("--first-row", type=int, default=7)
    v = sub.add_parser("coverage", help="how many formulas the Reconciliation sheet reaches")
    v.add_argument("workbook", type=Path)
    v.add_argument("--sheet", default="Reconciliation")
    v.add_argument("--workbook-col", default="E")
    v.add_argument("--first-row", type=int, default=7)
    v.add_argument("--min", type=float, help="fail when the share of formulas reached is below this, e.g. 0.9")
    e = sub.add_parser("example", help="write a small model with a Reconciliation sheet, to try the tool")
    e.add_argument("out", type=Path)
    e.add_argument("--break", dest="broken", action="store_true", help="with one formula typed wrong")
    r = sub.add_parser("recalc", help="recalculate a copy with LibreOffice")
    r.add_argument("workbook", type=Path)
    r.add_argument("out_dir", type=Path)
    g = sub.add_parser("same-as-git", help="compare files with their committed version, ignoring timestamps")
    g.add_argument("files", nargs="+")
    g.add_argument("--ref", default="HEAD")
    a = ap.parse_args(argv)

    if a.command == "check":
        layout = reconcile.Layout(sheet=a.sheet, item_col=a.item_col, summary_cell=a.summary_cell, yes=a.yes,
                                  first_row=a.first_row)
        if a.recalc:
            import tempfile

            from . import recalc
            with tempfile.TemporaryDirectory(prefix="excel-twin-") as tmp:
                values = evaluate.values_from_saved(recalc.recalc(a.workbook, Path(tmp)))
        elif a.formulas:
            values = evaluate.values_from_formulas(a.workbook)
        else:
            values = evaluate.values_from_saved(a.workbook)
        report = reconcile.check(values, layout=layout)
        report.print()
        if a.summary:
            with a.summary.open("a", encoding="utf-8") as f:
                f.write(report.markdown(a.workbook.name) + "\n")
        return 0 if report.ok else 1
    if a.command == "example":
        from . import example
        print(f"wrote {example.build(a.out, broken=a.broken)}")
        return 0
    if a.command == "coverage":
        from . import coverage
        layout = reconcile.Layout(sheet=a.sheet, workbook_col=a.workbook_col, first_row=a.first_row)
        cov = coverage.coverage(coverage.formulas_from_file(a.workbook), layout)
        cov.print()
        if a.min is not None and cov.share < a.min:
            print(f"::error::{cov.share:.1%} of formulas reached, below the minimum of {a.min:.1%}")
            return 1
        return 0
    if a.command == "recalc":
        from . import recalc
        print(f"recalculated -> {recalc.recalc(a.workbook, a.out_dir)}")
        return 0
    return 1 if determinism.check_against_git(a.files, a.ref) else 0


if __name__ == "__main__":
    sys.exit(main())
