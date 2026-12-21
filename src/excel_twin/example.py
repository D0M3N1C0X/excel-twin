"""
A small model, written the excel-twin way, to try the tool in a minute:

    excel-twin example model.xlsx              # Python computes, the workbook holds live formulas
    excel-twin check model.xlsx --formulas     # all 9 checks match
    excel-twin example broken.xlsx --break     # the same file with one formula typed wrong
    excel-twin check broken.xlsx --formulas    # 2 of 9 checks do not match

A quarterly payroll for four people: gross pay, a social-charges rate with a ceiling, and a bonus pool. The numbers
are made up. ``build`` is also a template: copy it, replace the model, keep the pattern.
"""
from pathlib import Path

from .determinism import normalise
from .evaluate import excel_round
from .write import Reconciliation

STAFF = [("Ana", "Sales", 4120.50, 0.10), ("Ben", "Sales", 3890.00, 0.08),
         ("Chiara", "Finance", 5235.75, 0.12), ("Dawid", "Finance", 4610.25, 0.05)]
RATE, CEILING, MONTHS = 0.2235, 5000.00, 3


def model() -> dict[str, float]:
    """The figures, computed in Python: what the workbook's formulas must reproduce. Rounded the way Excel rounds:
    Python's round() works on the binary number, so round(2608.245, 2) gives 2608.24 where Excel gives 2608.25, and a
    model that uses it disagrees with its own workbook by a cent (Ben's charges, here)."""
    out: dict[str, float] = {}
    for name, _, monthly, bonus in STAFF:
        gross = excel_round(monthly * MONTHS, 2)
        charges = excel_round(min(monthly, CEILING) * RATE * MONTHS, 2)
        out[f"{name} gross"], out[f"{name} charges"] = gross, charges
        out[f"{name} bonus"] = excel_round(gross * bonus, 2)
    out["Total cost"] = excel_round(sum(out.values()), 2)
    return out


def build(path: Path, broken: bool = False) -> Path:
    """Write the workbook: inputs, live formulas, and a Reconciliation sheet holding the Python figures."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Payroll"
    ws.append(["Quarterly payroll (made-up figures)"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Charges rate", RATE, "", "Ceiling", CEILING, "", "Months", MONTHS])
    ws.append([])
    ws.append(["Name", "Team", "Monthly pay", "Bonus %", "Gross", "Charges", "Bonus"])
    for c in ws[4]:
        c.font = Font(bold=True)
    for r, (name, team, monthly, bonus) in enumerate(STAFF, start=5):
        ws.append([name, team, monthly, bonus, f"=ROUND(C{r}*$H$2,2)", f"=ROUND(MIN(C{r},$E$2)*$B$2*$H$2,2)",
                   f"=ROUND(E{r}*D{r},2)"])
    last = 4 + len(STAFF)
    # the planted mistake: the ceiling left out of one person's charges (Chiara earns above it), the kind of
    # typo nobody sees in a total
    if broken:
        ws["F7"] = "=ROUND(C7*$B$2*$H$2,2)"
    ws[f"A{last + 2}"], ws[f"G{last + 2}"] = "Total cost", f"=ROUND(SUM(E5:G{last}),2)"
    ws[f"A{last + 2}"].font = Font(bold=True)

    figures = model()
    rec = Reconciliation()
    for r, (name, *_rest) in enumerate(STAFF, start=5):
        rec.add(f"Payroll!E{r}", figures[f"{name} gross"], item=f"{name}: gross")
        rec.add(f"Payroll!F{r}", figures[f"{name} charges"], item=f"{name}: charges")
    rec.add(f"Payroll!G{last + 2}", figures["Total cost"], item="Total cost")
    rec.write(wb)
    path = Path(path)
    wb.save(path)
    normalise(path)
    return path
