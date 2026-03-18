# Stage 3 Validation Report (2026-03-18)

## Scope

- Functional CLI automation
- Security guard automation
- Performance smoke automation
- Compatibility sample expansion

## Automated Results

- `OfficeHelperCppTest_CliFunctional.exe`: passed
  - verified `fill-word-template` CLI success path
  - verified `render-pptx` failure injection keeps `run_meta.json` and diagnostics artifacts
- `OfficeHelperCppTest_SecurityGuards.exe`: passed
  - verified ExcelJsonV0 sidecar absolute path rejection
  - verified ExcelJsonV0 sidecar `..` traversal neutralization
  - verified PPTX renderer invalid engine / missing input structured errors
  - verified Word template empty request rejection
- `OfficeHelperCppTest_CompatibilitySamples.exe`: passed
  - verified 4 Word sample files
  - verified 8 PPTX sample files
- `OfficeHelperCppTest_PerformanceSmoke.exe`: passed

## Performance Metrics

- Excel `semantic_l1` read
  - iterations: `3`
  - average: `64 ms`
  - max: `64 ms`
  - threshold: `4000 ms`
- Word template fill
  - iterations: `5`
  - average: `2.8 ms`
  - max: `4 ms`
  - threshold: `2000 ms`
- PPTX canonical read
  - iterations: `3`
  - average: `51.67 ms`
  - max: `53 ms`
  - threshold: `6000 ms`

## Baseline

- Full test report: `docs/all-test/test-report-20260318-140721.md`
- Result: `24 / 24` passed, `0` failed, `0` skipped
