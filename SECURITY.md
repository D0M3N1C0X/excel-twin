# Security

**excel-twin** is a small library that checks a spreadsheet's formulas against the Python model that wrote it. It
opens workbooks you give it and, for a recalculation, starts LibreOffice on your machine.

## Reporting a problem

Please report it privately, not as a public issue:
**[Report a vulnerability](https://github.com/D0M3N1C0X/excel-twin/security/advisories/new)** (the *Security* tab).
Say what you ran, on which file, and what happened. It is maintained by one person: expect an answer within a week.
Only the latest release is supported.

## What it is built to withstand

- **No shell.** LibreOffice is started with an argument list, never through a shell, so a file name cannot become a
  command; each run uses a throwaway LibreOffice profile.
- **No network.** The library reads and writes local files only.
- **Releases are built in CI**, and the release workflow publishes with PyPI's trusted publishing: no upload token is
  stored anywhere. CodeQL
  scans the code and the workflows on every change; Dependabot raises security fixes.

## What it does not try to defend against

- A hostile workbook opened by LibreOffice or openpyxl: run them on files you trust, as you would any office file.
