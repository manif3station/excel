# 2026-06-06 workbook, range, and CSV workflows

`excel` now supports the common worksheet workflows that were missing from the
initial package:

- `list-workbooks`
- `activate-workbook`
- `list-sheets`
- `range-get`
- `range-set`
- `find`
- `export-csv`
- `import-csv`

The new commands share explicit workbook and sheet targeting where relevant,
while keeping the summary-first CLI output and full JSON behind `-o json`.
