# EPIC-380

## Title

Align `excel` CLI output to the workspace default contract.

## Goal

Make `excel` present a human-readable summary by default while preserving full
JSON output behind `-o json`.

## Scope

- add a shared output-mode parser for `excel` CLI commands
- render readable summary tables for success and error cases
- preserve the fuller JSON payload behind `-o json`
- update tests, docs, and release evidence
