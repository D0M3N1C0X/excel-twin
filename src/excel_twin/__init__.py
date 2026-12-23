"""
excel-twin: prove that a spreadsheet's live formulas reproduce a Python model.

A model built in Python and delivered as an Excel workbook has two engines that can drift apart.
excel-twin checks that they agree: the workbook carries a Reconciliation sheet (one row per figure,
the Python value next to a live formula), a spreadsheet engine calculates it, and every row must
match while no cell holds a formula error.

    determinism   byte-stable .xlsx files: fixed timestamps, content comparison
    recalc        recalculate a copy with LibreOffice, so formulas carry values
    evaluate      read calculated values, or calculate in pure Python with Excel's rounding
    reconcile     the layout of the Reconciliation sheet and the check itself
    write         write the Reconciliation sheet from Python
    coverage      which formulas the Reconciliation sheet reaches, and which it never compares
    diff          what changed between two versions; above all, formulas that became fixed values
    lint          mistakes any workbook shows by itself: a formula that breaks its block, a number pasted over formulas
    mutate        plant one known error in a copy, to measure what the check can see
"""
from . import coverage, diff, lint, mutate
from ._cells import UnreadableWorkbook
from .coverage import Coverage, formulas_from_file
from .determinism import differences, normalise, same_content
from .diff import Diff
from .evaluate import excel_round, values_from_formulas, values_from_saved
from .lint import Lint
from .reconcile import ERRORS, Layout, Report, Values, check, count_checks, labelled_rows
from .write import Reconciliation

__all__ = ["ERRORS", "Coverage", "Diff", "Layout", "Lint", "Reconciliation", "Report", "Values", "check",
           "count_checks", "coverage", "diff", "differences", "excel_round", "formulas_from_file", "labelled_rows",
           "lint", "mutate",
           "normalise", "same_content", "UnreadableWorkbook", "values_from_formulas", "values_from_saved"]
__version__ = "0.5.0"
