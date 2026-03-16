# All-Test Docs And Runner

This folder contains:

- Format-specific test documentation:
  - `word/`
  - `excel/`
  - `pptx/`
- Project-level reports:
  - `existing-test-analysis-report.md`
  - `code-archiving-and-doc-structure.md`
  - `open-source-test-tools-research.md`
- Generated test logs and run reports:
  - `test-logs/<YYYYMMDD-HHMMSS>/`
  - `test-report-YYYYMMDD-HHMMSS.md`

## One-Click Run

From repo root:

```powershell
.\scripts\run_all_tests.ps1 -Config Debug -Build
```

Notes:
- The script runs all known test executables under `OfficeHelperCpp/build_codex/bin/<Config>/`.
- If you use a different build directory, pass `-BuildDir`.
- The report is written to `docs/all-test/test-report-YYYYMMDD-HHMMSS.md`.

