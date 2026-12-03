# Security Policy

## Scope & Privacy
- `ExcelImagePreview` runs entirely locally inside Microsoft Excel on Windows.
- It makes zero network requests, collects no telemetry, and never modifies workbook contents when previewing images.
- Temporary OOXML copy snapshots created for unsaved workbooks via `SaveCopyAs` are stored under `%TEMP%\ExcelImagePreview\snapshots\` and deleted immediately when the preview closes.

## Reporting a Vulnerability
Please report security issues privately via GitHub Security Advisories on the repository rather than opening a public issue.
