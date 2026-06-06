# excel

## Description

`excel` is a Developer Dashboard skill for controlling a visible Microsoft
Excel session on Windows, either locally or through SSH to a Windows host that
already has an interactive desktop session.

## Value

This skill gives DD a repeatable way to drive real Excel workbooks instead of
falling back to one-off PowerShell snippets or headless automation that cannot
touch the visible desktop session.

## Problem It Solves

Excel COM automation behaves differently when it runs in a headless SSH or
service context. Users who need to inspect or edit the same workbook they see
on screen need a bridge into the logged-in Windows desktop session.

## What It Does To Solve It

`excel` stores a small user-owned runtime config and then uses PowerShell plus
short-lived scheduled tasks to run workbook actions in the interactive Windows
session. That keeps Excel visible and lets DD commands target the same workbook
instance the user already has open.

## Developer Dashboard Feature Added

This skill adds:

- `dashboard excel.init`
- `dashboard excel.status`
- `dashboard excel.open`
- `dashboard excel.new`
- `dashboard excel.set-cell`
- `dashboard excel.get-cell`
- `dashboard excel.save-as`
- `dashboard excel.close-workbook`

By default these commands print a human-readable summary table. Use
`-o json` when you need the full JSON payload instead.

## Layout

- `cli/`
- `config/`
- `lib/Excel/`
- `docs/`
- `t/`
- `tickets/`

## Installation

Install the skill into Developer Dashboard by repo name:

```bash
dashboard skills install excel
```

## License

`excel` is released under the MIT License.

See [LICENSE](LICENSE).

## Runtime Config

The skill stores user-specific runtime config in:

```bash
~/.excel/config.json
```

If that file does not exist yet, every command except `dashboard excel.init`
returns a human-readable reminder that explains how to initialize the skill.
Use `-o json` if you need the full reminder payload.

## How To Use

Initialize a remote Windows host over SSH:

```bash
dashboard excel.init --ssh-server windows-host
```

Initialize a local Windows machine:

```bash
dashboard excel.init --local
```

Check the current Excel session visibility:

```bash
dashboard excel.status
```

Get the same status payload as full JSON:

```bash
dashboard excel.status -o json
```

Attach to a visible Excel session:

```bash
dashboard excel.open
```

Create a workbook:

```bash
dashboard excel.new
```

Write cells:

```bash
dashboard excel.set-cell A1=Hello A2=World
```

Read cells:

```bash
dashboard excel.get-cell A1 A2
```

Save the active workbook:

```bash
dashboard excel.save-as 'C:\Users\operator\Documents\test.xls'
```

Close the active workbook but leave Excel open:

```bash
dashboard excel.close-workbook
```

## Practical Examples

Normal case, target a remote Windows workstation and infer the SSH username
when possible:

```bash
dashboard excel.init --ssh-server windows-host
```

Normal case, pin the interactive Windows user explicitly:

```bash
dashboard excel.init --ssh-server windows-host --windows-user operator
```

Normal case, write to a specific worksheet:

```bash
dashboard excel.set-cell --sheet Sheet2 A1=Quarterly A2=Revenue
```

Normal case, read back values from that worksheet:

```bash
dashboard excel.get-cell --sheet Sheet2 A1 A2
```

## Edge Cases

- if the skill is not configured yet, the command returns a JSON reminder
  summary instead of failing with an unstructured stack trace, and `-o json`
  returns the fuller payload
- if `dashboard excel.set-cell` is called without assignments, it exits with a
  usage error
- if `dashboard excel.get-cell` is called without any addresses, it exits with
  a usage error
- if `dashboard excel.save-as` is called with zero or multiple paths, it exits
  with a usage error
- if there is no active workbook, the Windows-side task returns a structured
  error for commands that require one

## Supported Platforms

- Windows for live Excel automation
- Linux and macOS for packaging, config management, SSH dispatch, and automated
  test coverage

The automated release gate covers the packaging and bridge logic from the
shared Docker test environment. Live workbook automation still depends on a
Windows host that exposes Excel and an interactive desktop session.
