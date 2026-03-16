# Excel Test Plan

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Scope

In scope:
- `xlsx -> canonical JSON` (profile-driven, semantic levels L1-L5)
- `xlsx -> ExcelJsonV0 -> xlsx` (roundtrip focused schema in `docs/excel-db/schema`)
- Write-back operations (row/col/cell edits, merges) via JSON operations
- Lossless verification at package/part level (L1 verifier)

Out of scope (for now):
- full Excel calculation correctness (formula engine)
- advanced features (pivot charts, macros, external connections)

## 2. Test Strategy

- Unit tests:
  - Construct minimal XLSX packages using `ZipArchiveWriter` for deterministic coverage.
  - Validate extracted JSON fields (types, merges, styles, shared strings, rules, hyperlinks where implemented).
  - Validate writer mutations by inspecting updated XML parts in the output XLSX zip.
- Integration tests:
  - Use real assets in `test_excel/` to ensure broad compatibility.
- Lossless:
  - Prefer L1 “part hash” verification for roundtrip equivalence, with allowlist for expected differences.

## 3. Entry Points Under Test

- `OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(path, options?)`
- `OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(path, options?)`
- `OfficeHelperWrapper::WriteExcelFromJson(json, outPath)`
- `OfficeHelperWrapper::VerifyExcelRoundtripL1(original, roundtrip)`
- `OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(original, roundtrip, rulesJson)`

