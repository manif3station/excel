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
- `dashboard excel.set-cell`
- `dashboard excel.get-cell`
- `dashboard excel.save-as`
- `dashboard excel.close-workbook`

By default each command prints a human-readable summary table. Append
`-o json` when the caller needs the full JSON payload instead.
