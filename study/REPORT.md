# What a reconciliation sees

*A study of planted errors in the portfolio's eleven workbooks. Written by `study/report.py` from `study/results/`; every number below comes from there.*

## The answer

excel-twin's reconciliation compares 11,020 figures between Python and Excel across eleven workbooks, and every one matches. That proves the two engines agree. It does not prove that either is right, and it does not prove that every formula a reader sees was compared. To find out what the check actually sees, 540 errors of seven common kinds were planted one at a time, each copy was recalculated by LibreOffice, and the check was run on it.

- **243 of the 540 errors changed at least one value**; the other 297 changed nothing today (a pasted value, a boundary no row sits on, a range whose last row the formula never needed).
- **The check caught 202 of the 243 that changed a value (83%)** and let 41 through.
- **Where a check reaches, it caught 199 of 208 (96%).** In formulas no check reaches it caught 3 of 35, each time because the error ended in a formula error such as `#N/A`, which the check looks for in every cell.
- **32 of the 41 errors that got through sat in a formula no reconciliation row depends on.** The reconciliation reaches 393,751 of 412,005 formulas (95.6%). What it does not reach is partly helper columns on data sheets and, more visibly, the sheets a reader opens first, which repeat figures computed elsewhere: 18 of the 41 errors that got through were on a cover, summary, timeline, guide or dashboard.

So the honest claim is narrower than "11,020 figures reconciled": every reconciled figure is consistent between the two engines, and an error in a formula that feeds a reconciled figure rarely survives; an error on a sheet that only displays figures is caught only when it breaks into a formula error.

## How it was measured

1. **The workbooks.** The eleven delivered workbooks of the portfolio, each pinned to the last commit on `main` that changed it and checked against its sha256 (`study/workbooks.json`).
2. **The baseline.** Each workbook is recalculated by LibreOffice; all its reconciliation rows must match and no cell may hold a formula error, or the study stops.
3. **Coverage.** `excel_twin.coverage` reads every formula's references (cells, ranges, whole columns, other sheets; array formulas included) and follows them back from the cell each reconciliation row points at. A formula is *reached* when at least one checked figure depends on it. A range counts every formula inside it, so reach is an upper bound.
4. **The errors.** `excel_twin.mutate` plants one error per copy. For each of the seven kinds, up to 8 copies per workbook: a sheet drawn at random, then a formula on it that the kind can change. The kinds follow the spreadsheet error literature (Panko; Rajalingham and others):

   | Kind | Example |
   |---|---|
   | Range one row short | `SUM(B2:B40)` → `SUM(B2:B39)` |
   | Reference one row off | `=C5` → `=C6` |
   | Wrong operator | `+` ↔ `-`, `*` ↔ `/` |
   | Constant off by 10% | `0.25` → `0.275` |
   | Boundary included or not | `<` ↔ `<=` |
   | ROUND lost | `ROUND(x, 2)` → `x` |
   | Value pasted over formula | `=B3*B2` → `34.25` |

5. **The truth.** Each copy is recalculated; the error *changed a value* when any cell outside the Reconciliation sheet differs from the baseline by more than one part in a billion, the reconciliation's own tolerance.
6. **The check.** `excel_twin.check` on the recalculated copy: it fails on any row that does not match and on any formula error anywhere in the workbook.

The seed (20261217) was fixed in `study/run.py` before the first run and not changed after. Software: LibreOffice 24.2.7.2 420(Build:2), Python 3.13.18.

## Results

### By kind of error

| Kind | Planted | Changed a value | Caught | Got through | Changed nothing |
|---|---:|---:|---:|---:|---:|
| Range one row short | 88 | 42 | 40 (95%) | 2 | 46 |
| Reference one row off | 88 | 59 | 46 (78%) | 13 | 29 |
| Wrong operator | 88 | 69 | 58 (84%) | 11 | 19 |
| Constant off by 10% | 80 | 54 | 45 (83%) | 9 | 26 |
| Boundary included or not | 87 | 6 | 6 (100%) | 0 | 81 |
| ROUND lost | 21 | 13 | 7 (54%) | 6 | 8 |
| Value pasted over formula | 88 | 0 | 0 (–) | 0 | 88 |
| **All** | **540** | **243** | **202 (83%)** | **41** | **297** |

A pasted value changes nothing by construction: it shows today's number, so no check run today can see it. It is in the table to make that limit visible, not to score the check.

### By reach

| Where the error was | Planted | Changed a value | Caught | Got through |
|---|---:|---:|---:|---:|
| A formula a check reaches | 465 | 208 | 199 (96%) | 9 |
| A formula no check reaches | 75 | 35 | 3 (9%) | 32 |

Errors were planted on a sheet drawn at random, so sheets with few formulas (summaries, covers) are represented far more than their share of formulas. That is deliberate: a reader meets those sheets first.

The 9 errors that got through in reached formulas show why reach is an upper bound: a formula can feed a checked figure through a range that `INDEX`, a rank or a count reads only in part, so an error in it can move a value without moving the figure that is checked.

### A second check: comparing with the last version

A reconciliation looks at one version of the workbook. `excel-twin diff` compares two: the file as it was (here, the recalculated baseline, with each formula's last result saved) and the file as it is. It fails when a formula is lost: pasted over with a value, overwritten or deleted. Every planted error was planted again in the baseline and the copy compared with it (`study/diff_run.py`, no recalculation needed).

- **All 88 of the 88 values pasted over their formula failed the comparison**, the kind no reconciliation can see. 85 were named as pasted values (the constant equals the result the formula showed); 3 were formulas showing an empty text, whose pasted value is an empty cell, and were named as deleted formulas.
- **The other 452 errors edit a formula without removing it, and none failed the comparison**: a changed formula is reported, not judged, because most edits are intended.
- **In 540 of the 540 copies the comparison named exactly the one cell that was changed**, including 41 of the 41 errors that changed a value and got past the reconciliation. It says where to look; deciding whether the edit is right stays with the person who reads it.

The two checks answer different questions. The reconciliation asks whether the workbook agrees with the model today; the comparison asks what changed since the last version, and refuses a formula that turned into a number.

### A third check: the workbook on its own

`excel-twin lint` needs neither a Reconciliation sheet nor an earlier version: it reads every formula with its neighbours and flags a cell that breaks the pattern of its block (a formula that differs from the copies above and below it, a number between copies of one formula, a total that stops a row or two short) and every formula error. The same errors were planted again and each copy linted (`study/lint_run.py`); an error counts as flagged when the copy has a likely mistake at that cell that the baseline does not have.

- **It flagged 322 of the 540 planted errors (60%)**, with no setup at all.
- **209 of them were not caught by the reconciliation**, most because they change no value today, and 25 of the 41 errors that did change a value and got through. With the reconciliation, 411 of the 540 planted errors are seen by one check or the other.
- **The eleven workbooks themselves, which reconcile, gave 0 likely mistakes** in 445,076 formulas: the rules leave alone the first and last cell of a block, subtotals, ratios under the figures they compare, and formulas copied across rather than down.

| Kind of error | Planted | Flagged by lint | Share |
|---|---:|---:|---:|
| Range one row short | 88 | 41 | 47% |
| Reference one row off | 88 | 51 | 58% |
| Wrong operator | 88 | 55 | 62% |
| Constant off by 10% | 80 | 49 | 61% |
| Boundary included or not | 87 | 70 | 80% |
| ROUND lost | 21 | 16 | 76% |
| Value pasted over formula | 88 | 40 | 45% |

Lint is blind to an error copied down a whole column, and to a cell that is not part of a block. It points at cells that look wrong; whether they are wrong stays with the person who reads them.

### The lint on other people's workbooks

The eleven workbooks are built by scripts. `study/field.py` lints 1,154 that people made: the source files of [Finch](https://huggingface.co/datasets/FinWorkBench/Finch) (largely from the Enron and EUSES corpora), the reference files of [GDPval](https://huggingface.co/datasets/openai/gdpval) and the forum workbooks of [SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench). Nothing is planted, so there is no right answer to score against, only how much the lint says and about what.

- **530 have formulas, 2,001,962 in all**; a few large files that are versions of one another hold most of them.
- **141 cells in 37 workbooks break the pattern around them**, 103 once versions of the same file are counted once ([list](results/field.csv)). All were read one by one: each does differ from its neighbours, some clearly on purpose. Whether one is a mistake is for its author to say, so no precision is claimed.
- **26 of the 103 are the neighbour's formula with a small number added at the end**, a figure nudged by hand.
- **213,744 cells in error make 194 entries**: one copied formula with one error counts once, and a cell in error only because a cell it reads is does not count.

| Collection | Files | With formulas | Formulas | Flagged | Differs | Typed number | Short total | Errors | Cells in error |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Finch | 141 | 111 | 1,820,175 | 23 | 56 | 46 | 0 | 82 | 207,762 |
| GDPval | 101 | 46 | 4,129 | 6 | 1 | 16 | 2 | 0 | 0 |
| SpreadsheetBench | 912 | 373 | 177,658 | 8 | 5 | 15 | 0 | 112 | 5,982 |

The first run, with the rules of version 0.6.0, gave 234 such cells. Reading them led to three rules: a running series may restart anywhere, plain arithmetic on typed numbers is not a pattern, and a form that comes back four times in its line is a pattern of its own. The rules were therefore tuned on these files, and the count describes them rather than predicting a rate elsewhere. On the 540 planted errors they change nothing.

### By workbook

| Workbook | Checks | Formulas | Reached | Planted | Changed a value | Caught | Got through |
|---|---:|---:|---:|---:|---:|---:|---:|
| [ai-act-hr-readiness-kit](https://github.com/D0M3N1C0X/ai-act-hr-readiness-kit) | 838 | 1,180 | 76.4% | 40 | 16 | 7 | 9 |
| [controlli-cedolini](https://github.com/D0M3N1C0X/controlli-cedolini) | 1,789 | 23,272 | 95.6% | 56 | 18 | 12 | 6 |
| [engagement-survey-analytics](https://github.com/D0M3N1C0X/engagement-survey-analytics) | 286 | 32,484 | 99.3% | 56 | 34 | 27 | 7 |
| [equal-value-pay-ranges](https://github.com/D0M3N1C0X/equal-value-pay-ranges) | 2,117 | 186,435 | 94.3% | 48 | 20 | 19 | 1 |
| [hr-people-analytics](https://github.com/D0M3N1C0X/hr-people-analytics) | 121 | 40,394 | 99.9% | 48 | 27 | 22 | 5 |
| [job-architecture-and-levelling](https://github.com/D0M3N1C0X/job-architecture-and-levelling) | 2,486 | 4,060 | 94.1% | 48 | 20 | 16 | 4 |
| [pay-transparency-readiness-kit](https://github.com/D0M3N1C0X/pay-transparency-readiness-kit) | 582 | 52,778 | 99.7% | 48 | 19 | 15 | 4 |
| [recruiting-funnel-analytics](https://github.com/D0M3N1C0X/recruiting-funnel-analytics) | 138 | 4,716 | 99.7% | 53 | 26 | 26 | 0 |
| [strategic-workforce-plan](https://github.com/D0M3N1C0X/strategic-workforce-plan) | 750 | 5,359 | 86.6% | 48 | 18 | 18 | 0 |
| [vimeo-growth-case](https://github.com/D0M3N1C0X/vimeo-growth-case) | 209 | 655 | 93.6% | 47 | 24 | 23 | 1 |
| [workforce-cost-model](https://github.com/D0M3N1C0X/workforce-cost-model) | 1,704 | 60,672 | 91.8% | 48 | 21 | 17 | 4 |

## What got through

All 41 errors that changed a value and passed the check, with the formula before and after:

| Workbook | Cell | Kind | Reached | Before → after |
|---|---|---|---|---|
| ai-act-hr-readiness-kit | Fria!E20 | Range one row short | no | `=COUNTIF(E8:E19,"Yes")` → `=COUNTIF(E8:E18,"Yes")` |
| ai-act-hr-readiness-kit | Timeline!E5 | Reference one row off | no | `=Obligations!D18` → `=Obligations!D19` |
| ai-act-hr-readiness-kit | Literacy!B14 | Reference one row off | no | `=Register!B13` → `=Register!B14` |
| ai-act-hr-readiness-kit | Summary!F10 | Reference one row off | no | `=Workers!I18` → `=Workers!I19` |
| ai-act-hr-readiness-kit | Timeline!F5 | Wrong operator | no | `=D5-Settings!$C$4` → `=D5+Settings!$C$4` |
| ai-act-hr-readiness-kit | Timeline!F12 | Wrong operator | no | `=D12-Settings!$C$4` → `=D12+Settings!$C$4` |
| ai-act-hr-readiness-kit | Timeline!F13 | Wrong operator | no | `=D13-Settings!$C$4` → `=D13+Settings!$C$4` |
| ai-act-hr-readiness-kit | Timeline!F14 | Wrong operator | no | `=D14-Settings!$C$4` → `=D14+Settings!$C$4` |
| ai-act-hr-readiness-kit | Timeline!F8 | Wrong operator | no | `=D8-Settings!$C$4` → `=D8+Settings!$C$4` |
| controlli-cedolini | Anno!F33 | Range one row short | no | `=COUNTIF(C22:C30,"anagrafica")` → `=COUNTIF(C22:C29,"anagrafica")` |
| controlli-cedolini | Leggimi!C50 | Reference one row off | no | `=Riconciliazione!B3` → `=Riconciliazione!B4` |
| controlli-cedolini | Novembre 2026!J93 | Wrong operator | no | `=IF($A93="","",IF(OR(INDEX(CCNL!$Y$44:$Y$47,MATCH(Mese!$DU93,CCNL!$A$…` → `=IF($A93="","",IF(OR(INDEX(CCNL!$Y$44:$Y$47,MATCH(Mese!$DU93,CCNL!$A$…` |
| controlli-cedolini | Ponte!F12 | Constant off by 10% | no | `=D12*C12/13.5` → `=D12*C12/14.85` |
| controlli-cedolini | Novembre 2026!J106 | ROUND lost | no | `=IF($A106="","",IF(OR(INDEX(CCNL!$Y$44:$Y$47,MATCH(Mese!$DU106,CCNL!$…` → `=IF($A106="","",IF(OR(INDEX(CCNL!$Y$44:$Y$47,MATCH(Mese!$DU106,CCNL!$…` |
| controlli-cedolini | Ponte!H14 | ROUND lost | no | `=ROUND(E14-F14,2)` → `=(E14-F14)` |
| engagement-survey-analytics | Cover!C12 | Reference one row off | no | `=Reconciliation!B3` → `=Reconciliation!B4` |
| engagement-survey-analytics | Teams And Exits!F180 | Constant off by 10% | yes | `=COUNTIF($H$5:$H$211,"<"&H180)+COUNTIFS($H$5:$H$211,H180,$A$5:$A$211,…` → `=COUNTIF($H$5:$H$211,"<"&H180)+COUNTIFS($H$5:$H$211,H180,$A$5:$A$211,…` |
| engagement-survey-analytics | Teams And Exits!F53 | Constant off by 10% | yes | `=COUNTIF($H$5:$H$211,"<"&H53)+COUNTIFS($H$5:$H$211,H53,$A$5:$A$211,"<…` → `=COUNTIF($H$5:$H$211,"<"&H53)+COUNTIFS($H$5:$H$211,H53,$A$5:$A$211,"<…` |
| engagement-survey-analytics | Teams And Exits!H98 | ROUND lost | yes | `=ROUND(C98,9)` → `=(C98)` |
| engagement-survey-analytics | Teams And Exits!H110 | ROUND lost | yes | `=ROUND(C110,9)` → `=(C110)` |
| engagement-survey-analytics | Teams And Exits!H133 | ROUND lost | yes | `=ROUND(C133,9)` → `=(C133)` |
| engagement-survey-analytics | Teams And Exits!H18 | ROUND lost | yes | `=ROUND(C18,9)` → `=(C18)` |
| equal-value-pay-ranges | Employees!S295 | Reference one row off | no | `=(G295-N295)/(P295-N295)` → `=(G295-N295)/(P296-N295)` |
| hr-people-analytics | Cover!C14 | Reference one row off | no | `=Reconciliation!B3` → `=Reconciliation!B4` |
| hr-people-analytics | Warning Signs!H7 | Wrong operator | no | `=D7/G7` → `=D7*G7` |
| hr-people-analytics | Categories!F40 | Wrong operator | yes | `=IF(AND(D40>0,E40>0),(AVERAGEIFS(Data!$I$2:$I$4001,Data!$O$2:$O$4001,…` → `=IF(AND(D40>0,E40>0),(AVERAGEIFS(Data!$I$2:$I$4001,Data!$O$2:$O$4001,…` |
| hr-people-analytics | Warning Signs!D9 | Wrong operator | no | `=C9/B9` → `=C9*B9` |
| hr-people-analytics | Categories!D16 | Constant off by 10% | yes | `=COUNTIFS(Data!$O$2:$O$4001,1,Data!$E$2:$E$4001,A16,Data!$G$2:$G$4001…` → `=COUNTIFS(Data!$O$2:$O$4001,1.1,Data!$E$2:$E$4001,A16,Data!$G$2:$G$40…` |
| job-architecture-and-levelling | Guide!B8 | Reference one row off | no | `=Subfactors!C8` → `=Subfactors!C9` |
| job-architecture-and-levelling | Summary!C30 | Wrong operator | no | `=(A30-1)*Settings!$C$20` → `=(A30-1)/Settings!$C$20` |
| job-architecture-and-levelling | Summary!C30 | Constant off by 10% | no | `=(A30-1)*Settings!$C$20` → `=(A30-1.1)*Settings!$C$20` |
| job-architecture-and-levelling | Summary!C29 | Constant off by 10% | no | `=(A29-1)*Settings!$C$20` → `=(A29-1.1)*Settings!$C$20` |
| pay-transparency-readiness-kit | Cover!C31 | Reference one row off | no | `=Reconciliation!C3` → `=Reconciliation!C4` |
| pay-transparency-readiness-kit | Register!F8 | Reference one row off | no | `=Categories!R17` → `=Categories!R18` |
| pay-transparency-readiness-kit | Obligations!G6 | Reference one row off | no | `=IFERROR(EDATE(F6,Settings!$C$10),"n/a")` → `=IFERROR(EDATE(F6,Settings!$C$11),"n/a")` |
| pay-transparency-readiness-kit | Payroll!AF2588 | Wrong operator | yes | `=MIN(4,INT((AE2588-1)*4/COUNTIF($C$2:$C$3444,C2588))+1)` → `=MIN(4,INT((AE2588-1)*4*COUNTIF($C$2:$C$3444,C2588))+1)` |
| vimeo-growth-case | Summary!B9 | Reference one row off | no | `=Inputs!$C$6` → `=Inputs!$C$7` |
| workforce-cost-model | Cover!C39 | Reference one row off | no | `=Reconciliation!B3` → `=Reconciliation!B4` |
| workforce-cost-model | Scenarios!J21 | Constant off by 10% | no | `=I21/D21-1` → `=I21/D21-1.1` |
| workforce-cost-model | Dashboard!B44 | Constant off by 10% | no | `=EOMONTH(Settings!$C$6,16)` → `=EOMONTH(Settings!$C$6,17.6)` |
| workforce-cost-model | Backtest!I9 | Constant off by 10% | no | `=F9/D9-1` → `=F9/D9-1.1` |

## Sheets no check reaches

Of the 108 sheets outside the Reconciliation sheets, 11 hold formulas and no check reaches any of them. Most are covers whose one formula repeats the reconciliation's own summary line. 7 more hold ten or more formulas and fewer than half are reached.

| Workbook | Sheet | Reached |
|---|---|---:|
| ai-act-hr-readiness-kit | Cover | 0 of 1 |
| ai-act-hr-readiness-kit | Fria | 13 of 64 |
| ai-act-hr-readiness-kit | Summary | 9 of 32 |
| ai-act-hr-readiness-kit | Timeline | 1 of 61 |
| controlli-cedolini | Leggimi | 0 of 1 |
| engagement-survey-analytics | Cover | 0 of 1 |
| equal-value-pay-ranges | Cover | 0 of 1 |
| hr-people-analytics | Cover | 0 of 1 |
| job-architecture-and-levelling | Cover | 0 of 1 |
| job-architecture-and-levelling | Guide | 0 of 28 |
| pay-transparency-readiness-kit | Cover | 0 of 1 |
| pay-transparency-readiness-kit | Obligations | 8 of 20 |
| pay-transparency-readiness-kit | Register | 24 of 61 |
| pay-transparency-readiness-kit | Settings | 0 of 1 |
| pay-transparency-readiness-kit | Summary | 4 of 57 |
| vimeo-growth-case | Cover | 0 of 1 |
| workforce-cost-model | Cover | 0 of 1 |
| workforce-cost-model | Dashboard | 72 of 192 |

## What this does not show

- **Errors shared by both engines.** The reconciliation compares Python with Excel. When both read the same wrong input or implement the same misread rule, they agree and the check passes. Correctness needs tests against known answers; each analysis repository carries its own (planted effects in synthetic data, held-out labels, legal thresholds checked by hand).
- **One error at a time.** Real workbooks collect several; two errors can cancel or compound.
- **Only seven kinds.** Wrong-sheet references, misplaced absolute references after a copy and logic errors in a whole column are not simulated.
- **Today's data.** An error that changes nothing on today's data (a boundary no row sits on, a pasted value) can change a figure next month. Those copies are counted as *changed nothing*, which is true today and only today.
- **Reach is an upper bound.** A range counts every formula inside it, even when `INDEX` reads one cell.

## What follows for the portfolio

The figures a reader sees first should be among those checked. A reconciliation row for each figure on a summary or cover sheet costs one line in the build script and closes most of the gap this study found. That change belongs to each analysis repository and is not made here; `excel-twin coverage book.xlsx` shows any workbook's unreached formulas, and the browser demo lists them cell by cell.

## Reproduce

```bash
pip install -e ".[test]"         # and LibreOffice on PATH
python study/run.py              # about an hour on four cores; writes study/results/
python study/diff_run.py         # a few minutes; the same errors seen by excel-twin diff
python study/lint_run.py         # a few minutes; the same errors seen by excel-twin lint
python study/field.py DIR        # downloads other people's workbooks into DIR and lints them
python study/report.py           # writes this file, web/study.json and the article
```
