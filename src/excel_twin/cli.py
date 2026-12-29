"""
    excel-twin check BOOK.xlsx [--formulas | --recalc] [--sheet NAME] [--item-col B] [--summary-cell B3] [--yes Yes]
                               [--summary FILE]
    excel-twin coverage BOOK.xlsx [--sheet NAME] [--min SHARE]
    excel-twin diff OLD.xlsx NEW.xlsx [--summary FILE] [--all]    or    excel-twin diff BOOK.xlsx ... --git [REF]
    excel-twin example OUT.xlsx [--break | --plan]
    excel-twin lint BOOK.xlsx [BOOK ...] [--notes] [--summary FILE] [--html FILE_OR_DIR] [--lang en|it] [--github]
    excel-twin explain BOOK.xlsx [--html FILE] [--lang en|it]
    excel-twin text BOOK.xlsx      or    excel-twin text --setup
    excel-twin recalc BOOK.xlsx OUT_DIR
    excel-twin same-as-git FILE [FILE ...] [--ref HEAD]
"""
import argparse
import os
import sys
from pathlib import Path

from . import determinism, evaluate, reconcile


def main(argv: list[str] | None = None) -> int:
    from ._cells import UnreadableWorkbook
    try:
        return _main(argv)
    except UnreadableWorkbook as e:
        print(f"excel-twin: {e}", file=sys.stderr)
        return 2
    except FileNotFoundError as e:
        print(f"excel-twin: {f'{e.filename} does not exist' if e.filename else e}", file=sys.stderr)
        return 2


def _main(argv: list[str] | None = None) -> int:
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
    d = sub.add_parser("diff", help="what changed between two versions; fails when a formula became a value")
    d.add_argument("files", nargs="+", type=Path, metavar="BOOK", help="OLD NEW, or any number of files with --git")
    d.add_argument("--git", nargs="?", const="HEAD", metavar="REF",
                   help="compare the file with its version at this git revision (default HEAD)")
    d.add_argument("--summary", type=Path, help="append the result as Markdown to this file")
    d.add_argument("--all", action="store_true", help="also list changed and added formulas and changed inputs")
    li = sub.add_parser("lint", help="mistakes any workbook shows by itself: a formula that breaks its column, a "
                                     "number pasted over formulas, a total that leaves out a row")
    li.add_argument("files", nargs="+", type=Path, metavar="BOOK")
    li.add_argument("--notes", action="store_true", help="also list the numbers typed inside formulas")
    li.add_argument("--summary", type=Path, help="append the result as Markdown to this file")
    li.add_argument("--html", type=Path, metavar="PATH",
                    help="write a report to send: one HTML file with the mistakes, their likely fix and a map of each "
                         "sheet (a folder when several workbooks are given)")
    li.add_argument("--lang", choices=("en", "it"), default="en", help="language the report opens in (default en)")
    li.add_argument("--github", action="store_true", help="also print the mistakes as GitHub annotations")
    ex = sub.add_parser("explain", help="a guide to a workbook in plain words: its data, its calculations, its "
                                        "results and how the sheets are linked")
    ex.add_argument("workbook", type=Path)
    ex.add_argument("--html", type=Path, metavar="FILE", help="write the guide as one HTML file instead of Markdown")
    ex.add_argument("--lang", choices=("en", "it"), default="en", help="language of the guide (default en)")
    tx = sub.add_parser("text", help="a workbook as text, one line per cell, for git diff (textconv)")
    tx.add_argument("workbook", type=Path, nargs="?")
    tx.add_argument("--setup", action="store_true",
                    help="make git diff show workbooks as text in this repository: .gitattributes and git config")
    e = sub.add_parser("example", help="write a small model with a Reconciliation sheet, to try the tool")
    e.add_argument("out", type=Path)
    kind = e.add_mutually_exclusive_group()
    kind.add_argument("--break", dest="broken", action="store_true", help="with one formula typed wrong")
    kind.add_argument("--plan", action="store_true",
                      help="a sales plan with no Reconciliation sheet and three slips, to try excel-twin lint")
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
        print(f"wrote {example.build_plan(a.out) if a.plan else example.build(a.out, broken=a.broken)}")
        return 0
    if a.command == "explain":
        from . import explain
        doc = explain.guide(a.workbook, a.lang)
        if a.html:
            a.html.write_text(explain.html(doc, a.lang), encoding="utf-8")
            print(f"wrote {a.html}")
        else:
            print(explain.markdown(doc), end="")
        return 0
    if a.command == "coverage":
        from . import coverage
        layout = reconcile.Layout(sheet=a.sheet, workbook_col=a.workbook_col, first_row=a.first_row)
        cov = coverage.coverage_of_file(a.workbook, layout)
        cov.print()
        if a.min is not None and cov.share < a.min:
            print(f"::error::{cov.share:.1%} of formulas reached, below the minimum of {a.min:.1%}")
            return 1
        return 0
    if a.command == "diff":
        from . import diff
        if a.git is not None:
            pairs: list[tuple[str, Path | None, Path]] = [(f"{f} since {a.git}", None, f) for f in a.files]
        elif len(a.files) == 2:
            pairs = [(f"{a.files[0]} → {a.files[1]}", a.files[0], a.files[1])]
        else:
            ap.error("give two workbooks, OLD and NEW, or one or more with --git")
        lost = 0
        for name, old, new in pairs:
            try:
                result = diff.diff(old, new) if old is not None else diff.diff_against_git(new, a.git)
            except diff.NotInRevision as e:
                print(f"skipped: {e} (a new file has no earlier version)")
                continue
            except ValueError as e:
                print(f"excel-twin: {e}", file=sys.stderr)
                return 2
            print(f"## {name}")
            result.print()
            if a.all:
                for ch in result.of("changed", "added", "inputs"):
                    print(f"{ch.kind}: {ch.sheet}!{ch.cell}: {ch.before} -> {ch.after}")
            if a.summary:
                with a.summary.open("a", encoding="utf-8") as f:
                    f.write(result.markdown(name) + "\n")
            lost += not result.ok
        return 1 if lost else 0
    if a.command == "lint":
        from . import lint
        failed = 0
        if a.html and len(a.files) > 1:
            a.html.mkdir(parents=True, exist_ok=True)
        for path in a.files:
            if a.html:
                from .report import build
                found, page = build(path, a.lang)
                out = a.html / f"{path.stem}.html" if len(a.files) > 1 else a.html
                out.write_text(page, encoding="utf-8")
            else:
                found = lint.lint_file(path)
            if len(a.files) > 1:
                print(f"## {path}")
            found.print(notes=a.notes)
            if a.github:
                print("\n".join(found.annotations(path.as_posix())))
            if a.summary:
                with a.summary.open("a", encoding="utf-8") as f:
                    f.write(found.markdown(f"excel-twin lint {path.name}") + "\n")
            if a.html:
                print(f"  report -> {out}")
            failed += not found.ok
        return 1 if failed else 0
    if a.command == "text":
        from . import text
        if a.setup:
            for done in text.setup():
                print(done)
            return 0
        if a.workbook is None:
            ap.error("text needs a workbook, or --setup")
        sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[union-attr]
        sys.stdout.write(text.write(a.workbook))
        return 0
    if a.command == "recalc":
        from . import recalc
        print(f"recalculated -> {recalc.recalc(a.workbook, a.out_dir)}")
        return 0
    return 1 if determinism.check_against_git(a.files, a.ref) else 0


if __name__ == "__main__":
    sys.exit(main())
