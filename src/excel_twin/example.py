"""
A small model, written the excel-twin way, to try the tool in a minute:

    excel-twin example model.xlsx              # Python computes, the workbook holds live formulas
    excel-twin check model.xlsx --formulas     # all 9 checks match
    excel-twin example broken.xlsx --break     # the same file with one formula typed wrong
    excel-twin check broken.xlsx --formulas    # 2 of 9 checks do not match
    excel-twin example plan.xlsx --plan        # a sales plan with no Reconciliation sheet and three slips in it
    excel-twin lint plan.xlsx                  # finds the three, with the formula each cell should hold

A quarterly payroll for four people: gross pay, a social-charges rate with a ceiling, and a bonus pool. The numbers
are made up. ``build`` is also a template: copy it, replace the model, keep the pattern. ``build_plan`` writes a
monthly sales plan, the kind of sheet ``excel-twin lint`` is for: blocks of copied formulas, with three slips planted
where a reviewer would not look, and a growth rate typed into one row instead of read from its cell.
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


LINES = [("North", "Hardware", 18_400), ("North", "Software", 12_900), ("North", "Services", 7_350),
         ("Centre", "Hardware", 15_200), ("Centre", "Software", 10_450), ("Centre", "Services", 6_900),
         ("South", "Hardware", 11_800), ("South", "Software", 8_600), ("South", "Services", 5_250),
         ("Islands", "Hardware", 4_100), ("Islands", "Software", 3_300), ("Islands", "Services", 2_150),
         ("Online", "Software", 9_700), ("Online", "Services", 4_400)]
MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
GROWTH = 0.02
#: The slips ``build_plan`` plants, as ``excel-twin lint`` reports them: (cell, kind).
PLAN_SLIPS = [("H8", "inconsistent"), ("K11", "pasted"), ("F17", "short_total")]


def build_plan(path: Path) -> Path:
    """A monthly sales plan for 14 lines (made-up figures): January typed in, each later month the one before grown by
    the rate in Q3, a total per line and per month, each line's share. Planted: one formula reading the line above
    (H8), one month typed over its formula (K11), one monthly total that stops a row short (F17), and one line that
    grows by a rate typed into its formulas (row 14, a note rather than a mistake)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter as col

    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Plan"
    ws.append(["Sales plan 2027 (made-up figures)"])
    ws["A1"].font = Font(bold=True, size=14)
    ws["P2"], ws["Q2"] = "Growth", "Monthly"
    ws["P3"], ws["Q3"] = "rate", GROWTH
    ws.append(["Region", "Line", *MONTH_NAMES, "Year", "Share"])
    for head in ws[2][:16]:
        head.font = Font(bold=True)
    first, last = 3, 2 + len(LINES)
    total = last + 1
    for r, (region, line, january) in enumerate(LINES, start=first):
        ws.cell(r, 1, region)
        ws.cell(r, 2, line)
        ws.cell(r, 3, january)
        for c in range(4, 15):
            rate = "1.02" if r == 14 else "(1+$Q$3)"
            ws.cell(r, c, f"=ROUND({col(c - 1)}{r}*{rate},0)")
        ws.cell(r, 15, f"=SUM(C{r}:N{r})")
        ws.cell(r, 16, f"=O{r}/$O${total}")
    ws.cell(total, 1, "Total").font = Font(bold=True)
    for c in range(3, 16):
        ws.cell(total, c, f"=SUM({col(c)}{first}:{col(c)}{last})")
    # the slips
    ws["H8"] = "=ROUND(G7*(1+$Q$3),0)"                      # reads the line above: copied from the wrong row
    january = LINES[11 - first][2]
    ws["K11"] = round(january * (1 + GROWTH) ** 8)          # the month's figure, typed over its formula
    ws[f"F{total}"] = f"=SUM(F{first}:F{last - 1})"          # leaves out the last line
    path = Path(path)
    wb.save(path)
    normalise(path)
    return path
