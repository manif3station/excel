# Overview

`excel` is a Developer Dashboard skill that controls a visible Microsoft Excel
session on Windows.

It supports two execution models:

- local control on a Windows machine through PowerShell
- remote control over SSH to a Windows machine that already has an interactive
  desktop session

The skill uses a scheduled-task bridge for workbook actions so COM calls run in
the logged-in desktop session instead of the non-interactive SSH session. That
keeps Excel visible and lets the user work against the same workbook instance
that appears on screen.

The current command surface is:

- `dashboard excel.init`
- `dashboard excel.status`
- `dashboard excel.open`
- `dashboard excel.new`
- `dashboard excel.list-workbooks`
- `dashboard excel.activate-workbook`
- `dashboard excel.list-sheets`
- `dashboard excel.set-cell`
- `dashboard excel.get-cell`
- `dashboard excel.range-get`
- `dashboard excel.range-set`
- `dashboard excel.find`
- `dashboard excel.export-csv`
- `dashboard excel.import-csv`
- `dashboard excel.save-as`
- `dashboard excel.close-workbook`

By default each command prints a human-readable summary table. Append
`-o json` when the caller needs the full JSON payload instead.

The skill now covers the common workbook workflow:

- discover open workbooks and sheets
- activate a target workbook explicitly
- read and write rectangular ranges
- find text in a sheet
- import from local CSV and export to Windows CSV
