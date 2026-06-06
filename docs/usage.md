# Usage

## Installation

Install the skill into Developer Dashboard by repo name:

```bash
dashboard skills install excel
```

## Runtime Config

The skill stores user-owned runtime config under:

```bash
~/.excel/config.json
```

If the config does not exist yet, every command except `dashboard excel.init`
returns a human-readable reminder that explains how to initialize the skill.
Use `-o json` when you need the full payload instead.

## Output Modes

- default output is a human-readable summary table
- `-o json` returns the full JSON payload for the command

## Setup

Initialize against a remote Windows host over SSH:

```bash
dashboard excel.init --ssh-server windows-host
```

Initialize against a remote host and pin the interactive Windows username:

```bash
dashboard excel.init --ssh-server windows-host --windows-user operator
```

Initialize for local execution on a Windows machine:

```bash
dashboard excel.init --local
```

Remove one remembered SSH host:

```bash
dashboard excel.init --remove-ssh-server windows-host
```

## Normal Cases

Show the current Excel and Explorer session visibility:

```bash
dashboard excel.status
```

Show the full JSON status payload:

```bash
dashboard excel.status -o json
```

Attach to a visible Excel session and report workbook visibility:

```bash
dashboard excel.open
```

Create a new workbook:

```bash
dashboard excel.new
```

List the currently open workbooks:

```bash
dashboard excel.list-workbooks
```

Activate a workbook by name:

```bash
dashboard excel.activate-workbook Budget.xlsx
```

List sheets in the active workbook:

```bash
dashboard excel.list-sheets
```

Write two cells in the active sheet:

```bash
dashboard excel.set-cell A1=Hello A2=World
```

Read them back:

```bash
dashboard excel.get-cell A1 A2
```

Read a rectangular range:

```bash
dashboard excel.range-get --sheet Sheet2 A1:C5
```

Write a rectangular range from local CSV:

```bash
dashboard excel.range-set --sheet Sheet2 --input ./data.csv A1:C5
```

Find text inside the current worksheet:

```bash
dashboard excel.find --sheet Sheet2 Revenue
```

Export a range to a Windows CSV path:

```bash
dashboard excel.export-csv --sheet Sheet2 --range A1:C5 'C:\Users\operator\Documents\report.csv'
```

Import local CSV data into a worksheet:

```bash
dashboard excel.import-csv --sheet Sheet2 --start-cell B2 ./report.csv
```

Save the active workbook as legacy `.xls`:

```bash
dashboard excel.save-as 'C:\Users\operator\Documents\example.xls'
```

Close the active workbook while leaving Excel running:

```bash
dashboard excel.close-workbook
```

## Edge Cases

- if the config is missing, commands return a JSON reminder instead of an
  unstructured error
- if a workbook or sheet target does not exist, the command returns the
  structured bridge error instead of silently falling back to the wrong target
- if `dashboard excel.get-cell` is called without addresses, the skill exits
  with a usage error
- if `dashboard excel.range-set` is given CSV or inline data that does not
  match the target range dimensions, the bridge reports the mismatch
- if `dashboard excel.save-as` is called without exactly one Windows path, the
  skill exits with a usage error
- if there is no active workbook, `get-cell`, `save-as`, and
  `close-workbook` return the remote Excel error reported by the Windows task
