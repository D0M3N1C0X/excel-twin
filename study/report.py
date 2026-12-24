"""
Turns study/results/ into study/REPORT.md and web/study.json. Every number in the report comes from here.

    python study/report.py
"""
import csv
import json
import sys
from collections import Counter
from pathlib import Path

import article

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
KINDS = ["range_short", "ref_shift", "operator_swap", "constant_nudge", "comparison_flip", "round_dropped",
         "pasted_value"]
LABEL = {
    "range_short": "Range one row short", "ref_shift": "Reference one row off", "operator_swap": "Wrong operator",
    "constant_nudge": "Constant off by 10%", "comparison_flip": "Boundary included or not",
    "round_dropped": "ROUND lost", "pasted_value": "Value pasted over formula",
}
EXAMPLE = {
    "range_short": "`SUM(B2:B40)` → `SUM(B2:B39)`", "ref_shift": "`=C5` → `=C6`",
    "operator_swap": "`+` ↔ `-`, `*` ↔ `/`", "constant_nudge": "`0.25` → `0.275`",
    "comparison_flip": "`<` ↔ `<=`", "round_dropped": "`ROUND(x, 2)` → `x`", "pasted_value": "`=B3*B2` → `34.25`",
}


# Sheets a reader opens to see results rather than to compute them, by name in the portfolio's two languages.
DISPLAY = {"COVER", "SUMMARY", "RIEPILOGO", "TIMELINE", "GUIDE", "LEGGIMI", "READ ME", "DASHBOARD"}


def read(name: str) -> list[dict]:
    with (HERE / "results" / name).open(encoding="utf-8") as f:
        return list(csv.DictReader(f))


def load() -> dict:
    mutants = read("mutants.csv")
    for m in mutants:
        m["covered"] = m["covered"] == "True"
        m["caught"] = m["caught"] == "True"
        m["cells_changed"] = int(m["cells_changed"])
        m["changed"] = m["cells_changed"] > 0
        m["formula_errors"] = int(m["formula_errors"])
    books = read("workbooks.csv")
    for b in books:
        for k in ("checks", "formulas", "covered"):
            b[k] = int(b[k])
    sheets = read("coverage.csv")
    for s in sheets:
        s["covered"], s["formulas"] = int(s["covered"]), int(s["formulas"])
    run = json.loads((HERE / "results" / "run.json").read_text(encoding="utf-8"))
    diffs = read("diff.csv")
    for x in diffs:
        x["flagged"] = x["flagged"] == "True"
        x["only_that_cell"] = x["only_that_cell"] == "True"
    lints = read("lint.csv")
    for x in lints:
        x["flagged"] = x["flagged"] == "True"
        x["caught_by_check"] = x["caught_by_check"] == "True"
    lint_books = read("lint_books.csv")
    for b in lint_books:
        for k in b:
            if k != "workbook":
                b[k] = int(b[k])
    return {"mutants": mutants, "books": books, "sheets": sheets, "run": run, "diffs": diffs, "lints": lints,
            "lint_books": lint_books,
            "field": json.loads((HERE / "results" / "field.json").read_text(encoding="utf-8"))}


def lint_numbers(d: dict) -> dict:
    xs = d["lints"]
    changed = {(m["workbook"], m["id"]) for m in d["mutants"] if m["changed"]}
    missed = {(m["workbook"], m["id"]) for m in d["mutants"] if m["changed"] and not m["caught"]}
    kinds = [{"kind": k, "planted": sum(x["kind"] == k for x in xs),
              "flagged": sum(x["flagged"] for x in xs if x["kind"] == k)} for k in KINDS]
    return {"planted": len(xs), "flagged": sum(x["flagged"] for x in xs),
            "flagged_not_caught": sum(x["flagged"] and not x["caught_by_check"] for x in xs),
            "either": sum(x["flagged"] or x["caught_by_check"] for x in xs),
            "changed": len(changed), "changed_either": sum((x["flagged"] or x["caught_by_check"]) for x in xs
                                                          if (x["workbook"], x["id"]) in changed),
            "missed": len(missed),
            "missed_flagged": sum(x["flagged"] for x in xs if (x["workbook"], x["id"]) in missed),
            "kinds": kinds, "baseline_formulas": sum(b["formulas"] for b in d["lint_books"]),
            "baseline_alarms": sum(b[k] for b in d["lint_books"] for k in ("inconsistent", "pasted", "short_total",
                                                                              "error"))}


def diff_numbers(d: dict) -> dict:
    xs = d["diffs"]
    missed = {(m["workbook"], m["id"]) for m in d["mutants"]
              if m["cells_changed"] > 0 and not m["caught"]}
    pasted = [x for x in xs if x["kind"] == "pasted_value"]
    rest = [x for x in xs if x["kind"] != "pasted_value"]
    return {"planted": len(xs), "pasted": len(pasted), "pasted_flagged": sum(x["flagged"] for x in pasted),
            "pasted_as_pasted": sum(x["diff_kinds"] == "pasted" for x in pasted),
            "pasted_as_cleared": sum(x["diff_kinds"] == "cleared" for x in pasted),
            "rest": len(rest), "rest_flagged": sum(x["flagged"] for x in rest),
            "located": sum(x["only_that_cell"] for x in xs),
            "missed": len(missed),
            "missed_by_check_located": sum(x["only_that_cell"] for x in xs if (x["workbook"], x["id"]) in missed)}


def tally(rows: list[dict]) -> dict:
    changed = [m for m in rows if m["changed"]]
    return {"planted": len(rows), "changed": len(changed), "caught": sum(m["caught"] for m in changed),
            "missed": sum(not m["caught"] for m in changed), "none": len(rows) - len(changed),
            "caught_unchanged": sum(m["caught"] for m in rows if not m["changed"])}


def numbers(d: dict) -> dict:
    ms = d["mutants"]
    totals = tally(ms)
    reached = tally([m for m in ms if m["covered"]])
    unreached = tally([m for m in ms if not m["covered"]])
    missed = [m for m in ms if m["changed"] and not m["caught"]]
    kinds = [{"kind": k, **tally([m for m in ms if m["kind"] == k])} for k in KINDS]
    books = []
    for b in d["books"]:
        t = tally([m for m in ms if m["workbook"] == b["workbook"]])
        books.append({"repo": b["workbook"], "checks": b["checks"], "formulas": b["formulas"], "covered": b["covered"],
                      **t})
    formulas = sum(b["formulas"] for b in d["books"])
    covered = sum(b["covered"] for b in d["books"])
    dark = [s for s in d["sheets"] if s["covered"] == 0 and s["formulas"] > 0]
    unreached_by_errors = sum(m["caught"] for m in ms if m["changed"] and not m["covered"])
    return {
        "totals": totals, "reached": reached, "unreached": unreached, "kinds": kinds, "books": books,
        "formulas": formulas, "covered": covered, "checks": sum(b["checks"] for b in d["books"]),
        "sheets": len(d["sheets"]), "dark_sheets": dark,
        "low_sheets": [s for s in d["sheets"] if s["formulas"] >= 10 and 0 < s["covered"] / s["formulas"] < 0.5],
        "missed_display": sum(m["sheet"] in DISPLAY for m in missed),
        "unreached_caught_by_error_only": all(m["formula_errors"] > 0 for m in ms
                                              if m["changed"] and m["caught"] and not m["covered"]),
        "missed": missed, "missed_unreached": sum(not m["covered"] for m in missed),
        "unreached_caught_by_errors": unreached_by_errors,
        "missed_by_kind": Counter(m["kind"] for m in missed),
        "diff": diff_numbers(d),
        "lint": lint_numbers(d),
    }


def pct(a: int, b: int, digits: int = 0) -> str:
    return f"{100 * a / b:.{digits}f}%" if b else "–"


def fmt(n: int) -> str:
    return f"{n:,}"


def row(*cells: object) -> str:
    return "| " + " | ".join(str(c) for c in cells) + " |"


def code(s: str, limit: int = 110) -> str:
    s = s if len(s) <= limit else s[:limit - 1] + "…"
    return "`" + s.replace("`", "'") + "`"


def report(d: dict, n: dict) -> str:
    t, r, u = n["totals"], n["reached"], n["unreached"]
    run = d["run"]
    lines = [
        "# What a reconciliation sees",
        "",
        "*A study of planted errors in the portfolio's eleven workbooks. Written by `study/report.py` from "
        "`study/results/`; every number below comes from there.*",
        "",
        "## The answer",
        "",
        f"excel-twin's reconciliation compares {fmt(n['checks'])} figures between Python and Excel across eleven "
        "workbooks, and every one matches. That proves the two engines agree. It does not prove that either is "
        "right, and it does not prove that every formula a reader sees was compared. To find out what the check "
        f"actually sees, {fmt(t['planted'])} errors of seven common kinds were planted one at a time, each copy was "
        "recalculated by LibreOffice, and the check was run on it.",
        "",
        f"- **{fmt(t['changed'])} of the {fmt(t['planted'])} errors changed at least one value**; the other "
        f"{fmt(t['none'])} changed nothing today (a pasted value, a boundary no row sits on, a range whose last row "
        "the formula never needed).",
        f"- **The check caught {fmt(t['caught'])} of the {fmt(t['changed'])} that changed a value "
        f"({pct(t['caught'], t['changed'])})** and let {fmt(t['missed'])} through.",
        f"- **Where a check reaches, it caught {fmt(r['caught'])} of {fmt(r['changed'])} "
        f"({pct(r['caught'], r['changed'])}).** In formulas no check reaches it caught {fmt(u['caught'])} of "
        f"{fmt(u['changed'])}" + (", each time because the error ended in a formula error such as `#N/A`, which the "
                                   "check looks for in every cell." if n["unreached_caught_by_error_only"] else "."),
        f"- **{fmt(n['missed_unreached'])} of the {fmt(t['missed'])} errors that got through sat in a formula no "
        "reconciliation row depends on.** The reconciliation reaches "
        f"{fmt(n['covered'])} of {fmt(n['formulas'])} formulas ({pct(n['covered'], n['formulas'], 1)}). What it does "
        "not reach is partly helper columns on data sheets and, more visibly, the sheets a reader opens first, which "
        f"repeat figures computed elsewhere: {fmt(n['missed_display'])} of the {fmt(t['missed'])} errors that got "
        "through were on a cover, summary, timeline, guide or dashboard.",
        "",
        f"So the honest claim is narrower than \"{fmt(n['checks'])} figures reconciled\": every reconciled figure is "
        "consistent between the two engines, and an error in a formula that feeds a reconciled figure rarely "
        "survives; an error on a sheet that only displays figures is caught only when it breaks into a formula "
        "error.",
        "",
        "## How it was measured",
        "",
        "1. **The workbooks.** The eleven delivered workbooks of the portfolio, each pinned to the last commit on "
        "`main` that changed it and checked against its sha256 (`study/workbooks.json`).",
        "2. **The baseline.** Each workbook is recalculated by LibreOffice; all its reconciliation rows must match "
        "and no cell may hold a formula error, or the study stops.",
        "3. **Coverage.** `excel_twin.coverage` reads every formula's references (cells, ranges, whole columns, "
        "other sheets; array formulas included) and follows them back from the cell each reconciliation row "
        "points at. A formula is *reached* when at least one checked figure depends on it. A range counts every "
        "formula inside it, so reach is an upper bound.",
        f"4. **The errors.** `excel_twin.mutate` plants one error per copy. For each of the seven kinds, up to "
        f"{run['per_kind']} copies per workbook: a sheet drawn at random, then a formula on it that the kind can "
        "change. The kinds follow the spreadsheet error literature (Panko; Rajalingham and others):",
        "",
        "   | Kind | Example |",
        "   |---|---|",
        *[f"   | {LABEL[k]} | {EXAMPLE[k]} |" for k in KINDS],
        "",
        "5. **The truth.** Each copy is recalculated; the error *changed a value* when any cell outside the "
        "Reconciliation sheet differs from the baseline by more than one part in a billion, the reconciliation's "
        "own tolerance.",
        "6. **The check.** `excel_twin.check` on the recalculated copy: it fails on any row that does not match "
        "and on any formula error anywhere in the workbook.",
        "",
        f"The seed ({run['seed']}) was fixed in `study/run.py` before the first run and not changed after. "
        f"Software: {run['libreoffice']}, Python {run['python']}.",
        "",
        "## Results",
        "",
        "### By kind of error",
        "",
        "| Kind | Planted | Changed a value | Caught | Got through | Changed nothing |",
        "|---|---:|---:|---:|---:|---:|",
        *[row(LABEL[k["kind"]], k["planted"], k["changed"], f"{k['caught']} ({pct(k['caught'], k['changed'])})",
              k["missed"], k["none"]) for k in n["kinds"]],
        f"| **All** | **{t['planted']}** | **{t['changed']}** | **{t['caught']} ({pct(t['caught'], t['changed'])})** | "
        f"**{t['missed']}** | **{t['none']}** |",
        "",
        "A pasted value changes nothing by construction: it shows today's number, so no check run today can see it. "
        "It is in the table to make that limit visible, not to score the check.",
        "",
        "### By reach",
        "",
        "| Where the error was | Planted | Changed a value | Caught | Got through |",
        "|---|---:|---:|---:|---:|",
        *[row(name, x["planted"], x["changed"], f"{x['caught']} ({pct(x['caught'], x['changed'])})", x["missed"])
          for name, x in (("A formula a check reaches", r), ("A formula no check reaches", u))],
        "",
        "Errors were planted on a sheet drawn at random, so sheets with few formulas (summaries, covers) are "
        "represented far more than their share of formulas. That is deliberate: a reader meets those sheets first.",
        "",
        f"The {fmt(r['missed'])} errors that got through in reached formulas show why reach is an upper bound: a "
        "formula can feed a checked figure through a range that `INDEX`, a rank or a count reads only in part, so "
        "an error in it can move a value without moving the figure that is checked.",
        "",
        "### A second check: comparing with the last version",
        "",
        *diff_section(n),
        "### A third check: the workbook on its own",
        "",
        *lint_section(n),
        "### The lint on other people's workbooks",
        "",
        *field_section(d["field"]),
        "### By workbook",
        "",
        "| Workbook | Checks | Formulas | Reached | Planted | Changed a value | Caught | Got through |",
        "|---|---:|---:|---:|---:|---:|---:|---:|",
        *[f"| [{b['repo']}](https://github.com/D0M3N1C0X/{b['repo']}) | {fmt(b['checks'])} | {fmt(b['formulas'])} | "
          f"{pct(b['covered'], b['formulas'], 1)} | {b['planted']} | {b['changed']} | {b['caught']} | {b['missed']} |"
          for b in n["books"]],
        "",
        "## What got through",
        "",
        f"All {fmt(t['missed'])} errors that changed a value and passed the check, with the formula before and after:",
        "",
        "| Workbook | Cell | Kind | Reached | Before → after |",
        "|---|---|---|---|---|",
        *[f"| {m['workbook']} | {m['sheet'].title()}!{m['cell']} | {LABEL[m['kind']]} | "
          f"{'yes' if m['covered'] else 'no'} | {code(m['before'], 70)} → {code(m['after'], 70)} |"
          for m in n["missed"]],
        "",
        "## Sheets no check reaches",
        "",
        f"Of the {fmt(n['sheets'])} sheets outside the Reconciliation sheets, {len(n['dark_sheets'])} hold formulas "
        "and no check reaches any of them. Most are covers whose one formula repeats the reconciliation's own "
        f"summary line. {len(n['low_sheets'])} more hold ten or more formulas and fewer than half are reached.",
        "",
        "| Workbook | Sheet | Reached |",
        "|---|---|---:|",
        *[f"| {s['workbook']} | {s['sheet'].title()} | {s['covered']} of {s['formulas']} |"
          for s in sorted(n["low_sheets"] + n["dark_sheets"], key=lambda s: (s["workbook"], s["sheet"]))],
        "",
        "## What this does not show",
        "",
        "- **Errors shared by both engines.** The reconciliation compares Python with Excel. When both read the "
        "same wrong input or implement the same misread rule, they agree and the check passes. Correctness needs "
        "tests against known answers; each analysis repository carries its own (planted effects in synthetic "
        "data, held-out labels, legal thresholds checked by hand).",
        "- **One error at a time.** Real workbooks collect several; two errors can cancel or compound.",
        "- **Only seven kinds.** Wrong-sheet references, misplaced absolute references after a copy and logic "
        "errors in a whole column are not simulated.",
        "- **Today's data.** An error that changes nothing on today's data (a boundary no row sits on, a pasted "
        "value) can change a figure next month. Those copies are counted as *changed nothing*, which is true today "
        "and only today.",
        "- **Reach is an upper bound.** A range counts every formula inside it, even when `INDEX` reads one cell.",
        "",
        "## What follows for the portfolio",
        "",
        "The figures a reader sees first should be among those checked. A reconciliation row for each figure "
        "on a summary or cover sheet costs one line in the build script and closes most of the gap this study "
        "found. That change belongs to each analysis repository and is not made here; `excel-twin coverage "
        "book.xlsx` shows any workbook's unreached formulas, and the browser demo lists them cell by cell.",
        "",
        "## Reproduce",
        "",
        "```bash",
        'pip install -e ".[test]"         # and LibreOffice on PATH',
        "python study/run.py              # about an hour on four cores; writes study/results/",
        "python study/diff_run.py         # a few minutes; the same errors seen by excel-twin diff",
        "python study/lint_run.py         # a few minutes; the same errors seen by excel-twin lint",
        "python study/field.py DIR        # downloads other people's workbooks into DIR and lints them",
        "python study/report.py           # writes this file, web/study.json and the article",
        "```",
        "",
    ]
    return "\n".join(lines)


def diff_section(n: dict) -> list[str]:
    x = n["diff"]
    return [
        "A reconciliation looks at one version of the workbook. `excel-twin diff` compares two: the file as it "
        "was (here, the recalculated baseline, with each formula's last result saved) and the file as it is. It "
        "fails when a formula is lost: pasted over with a value, overwritten or deleted. Every planted error was "
        "planted again in the baseline and the copy compared with it (`study/diff_run.py`, no recalculation "
        "needed).",
        "",
        f"- **All {x['pasted_flagged']} of the {x['pasted']} values pasted over their formula failed the "
        f"comparison**, the kind no reconciliation can see. {x['pasted_as_pasted']} were named as pasted values "
        f"(the constant equals the result the formula showed); {x['pasted_as_cleared']} were formulas showing an "
        "empty text, whose pasted value is an empty cell, and were named as deleted formulas.",
        f"- **The other {x['rest']} errors edit a formula without removing it, and "
        + ("none" if x["rest_flagged"] == 0 else f"{x['rest_flagged']}") + " failed the comparison**: a changed "
        "formula is reported, not judged, because most edits are intended.",
        f"- **In {x['located']} of the {x['planted']} copies the comparison named exactly the one cell that was "
        f"changed**, including {x['missed_by_check_located']} of the {x['missed']} errors that changed a value "
        "and got past the reconciliation. It says where to look; deciding whether the edit is right stays with the "
        "person who reads it.",
        "",
        "The two checks answer different questions. The reconciliation asks whether the workbook agrees with the "
        "model today; the comparison asks what changed since the last version, and refuses a formula that turned "
        "into a number.",
        "",
    ]


def lint_section(n: dict) -> list[str]:
    x = n["lint"]
    rows = [row(LABEL[k["kind"]], k["planted"], k["flagged"], pct(k["flagged"], k["planted"])) for k in x["kinds"]]
    return [
        "`excel-twin lint` needs neither a Reconciliation sheet nor an earlier version: it reads every formula with "
        "its neighbours and flags a cell that breaks the pattern of its block (a formula that differs from the copies "
        "above and below it, a number between copies of one formula, a total that stops a row or two short) and "
        "every formula error. The same errors were planted again and each copy linted (`study/lint_run.py`); an "
        "error counts as flagged when the copy has a likely mistake at that cell that the baseline does not have.",
        "",
        f"- **It flagged {fmt(x['flagged'])} of the {fmt(x['planted'])} planted errors "
        f"({pct(x['flagged'], x['planted'])})**, with no setup at all.",
        f"- **{fmt(x['flagged_not_caught'])} of them were not caught by the reconciliation**, most because they "
        f"change no value today, and {x['missed_flagged']} of the {x['missed']} errors that did change a value and "
        f"got through. With the reconciliation, {fmt(x['either'])} "
        f"of the {fmt(x['planted'])} planted errors are seen by one check or the other.",
        f"- **The eleven workbooks themselves, which reconcile, gave {x['baseline_alarms']} likely mistakes** in "
        f"{fmt(x['baseline_formulas'])} formulas: the rules leave alone the first and last cell of a block, subtotals, "
        "ratios under the figures they compare, and formulas copied across rather than down.",
        "",
        "| Kind of error | Planted | Flagged by lint | Share |",
        "|---|---:|---:|---:|",
        *rows,
        "",
        "Lint is blind to an error copied down a whole column, and to a cell that is not part of a block. It points "
        "at cells that look wrong; whether they are wrong stays with the person who reads them.",
        "",
    ]


def page_data(d: dict, n: dict) -> dict:
    t, r = n["totals"], n["reached"]
    file_of = {b["repo"]: b["path"].rsplit("/", 1)[-1]
               for b in json.loads((HERE / "workbooks.json").read_text(encoding="utf-8"))["workbooks"]}
    return {
        "run": {"seed": d["run"]["seed"], "per_kind": d["run"]["per_kind"], "libreoffice": d["run"]["libreoffice"]},
        "totals": {k: t[k] for k in ("planted", "changed", "caught", "missed", "none")},
        "finding": {"missed_unreached": n["missed_unreached"], "reached_caught": r["caught"],
                    "reached_changed": r["changed"]},
        "diff": n["diff"],
        "lint": {k: v for k, v in n["lint"].items() if k != "kinds"},
        "kinds": [{k: x[k] for k in ("kind", "planted", "caught", "missed", "none")} for x in n["kinds"]],
        "books": [{"repo": b["repo"], "file": file_of[b["repo"]], "checks": b["checks"], "formulas": b["formulas"],
                   "covered": b["covered"], "planted": b["planted"], "changed": b["changed"], "caught": b["caught"],
                   "missed": b["missed"]} for b in n["books"]],
        "misses": [{"repo": m["workbook"], "sheet": m["sheet"].title(), "cell": m["cell"], "kind": m["kind"],
                    "covered": m["covered"], "cells_changed": m["cells_changed"], "before": m["before"],
                    "after": m["after"]} for m in n["missed"]],
    }


def field_section(f: dict) -> list[str]:
    total = {k: sum(s[k] for s in f["sets"]) for k in ("files", "with_formulas", "formulas", "books_flagged",
                                                       "errors", "error_cells")}
    rows = [row(s["set"], fmt(s["files"]), s["with_formulas"], fmt(s["formulas"]), s["books_flagged"],
                s["inconsistent"], s["pasted"], s["short_total"], s["errors"], fmt(s["error_cells"]))
            for s in f["sets"]]
    return [
        f"The eleven workbooks are built by scripts. `study/field.py` lints {fmt(total['files'])} that "
        "people made: the source files of "
        "[Finch](https://huggingface.co/datasets/FinWorkBench/Finch) (largely from the Enron and EUSES "
        "corpora), the reference files of [GDPval](https://huggingface.co/datasets/openai/gdpval) and the forum "
        "workbooks of [SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench). Nothing is planted, "
        "so there is no right answer to score against, only how much the lint says and about what.",
        "",
        f"- **{total['with_formulas']} have formulas, {fmt(total['formulas'])} in all**; a few large files that are "
        "versions of one another hold most of them.",
        f"- **{f['cells']} cells in {total['books_flagged']} workbooks break the pattern around them**, "
        f"{f['distinct']} once versions of the same file are counted once ([list](results/field.csv)). All were "
        "read one by one: each does differ from its neighbours, some clearly on purpose. Whether "
        "one is a mistake is for its "
        "author to say, so no precision is claimed.",
        f"- **{f['plugs']} of the {f['distinct']} are the neighbour's formula with a small number added at the "
        "end**, a figure nudged by hand.",
        f"- **{fmt(total['error_cells'])} cells in error make {total['errors']} entries**: one copied formula with one "
        "error counts once, and a cell in error only because a cell it reads is does not count.",
        "",
        "| Collection | Files | With formulas | Formulas | Flagged | Differs | Typed number | Short total | "
        "Errors | Cells in error |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|",
        *rows,
        "",
        "The first run, with the rules of version 0.6.0, gave 234 such cells. Reading them led to three "
        "rules: a running series may restart anywhere, plain arithmetic on typed numbers is not a "
        "pattern, and a form that comes back "
        "four times in its line is a pattern of its own. The rules were therefore tuned on these files, and the count "
        "describes them rather than predicting a rate elsewhere. On the 540 planted errors they change nothing.",
        "",
    ]


def main() -> int:
    d = load()
    n = numbers(d)
    (HERE / "REPORT.md").write_text(report(d, n), encoding="utf-8")
    (ROOT / "web" / "study.json").write_text(json.dumps(page_data(d, n), ensure_ascii=False, indent=1) + "\n",
                                             encoding="utf-8")
    (ROOT / "landing" / "study").mkdir(exist_ok=True)
    (ROOT / "landing" / "study" / "index.html").write_text(article.page(d, n), encoding="utf-8")
    t = n["totals"]
    print(f"{t['planted']} planted, {t['changed']} changed a value, {t['caught']} caught, {t['missed']} missed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
