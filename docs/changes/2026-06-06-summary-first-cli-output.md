# 2026-06-06 summary-first CLI output

`excel` now follows the workspace CLI output default:

- human-readable summary tables by default
- full JSON payloads behind `-o json`

This keeps normal CLI use readable while preserving the full machine-readable
contract for callers that need structured data.
