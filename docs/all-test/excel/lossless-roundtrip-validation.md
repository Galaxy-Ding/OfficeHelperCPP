# Excel Lossless Conversion Validation

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Definition Of "Lossless" (Excel)

For `.xlsx`, byte-identical restore is usually not practical because:
- ZIP entry ordering can change
- writers can normalize XML formatting and relationship ids

So the project uses a pragmatic, deterministic definition:

- **L1 lossless**: package part equivalence by hash
  - Decompress both packages
  - Compare the set of parts (paths)
  - For each part, compare `sha256(part_bytes)`
  - Allowlist rules can exclude known “expected differences” for some parts

## 2. Current Implementation

Entry points:
- `OfficeHelperWrapper::VerifyExcelRoundtripL1(original, roundtrip)`
- `OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(original, roundtrip, rulesJson)`

Report JSON includes:
- `passed`
- `missing_parts`, `extra_parts`
- `mismatched_parts`

## 3. Verification Procedures

### 3.1 ExcelJsonV0 Roundtrip (No-Op)

Procedure:
1. Export v0 JSON from a source XLSX with `AnalyzeExcelToExcelJsonV0`.
2. Write back with `WriteExcelFromJson`.
3. Run `VerifyExcelRoundtripL1` and require `passed=true`.

Covered by:
- `EX-V0-001`.

### 3.2 Real Asset Regression

Procedure:
1. Choose a small curated subset of `test_excel/*.xlsx` (3-5 files).
2. Export v0 JSON (inline or sidecar).
3. Write back and verify with L1 (with allowlist if needed).

Acceptance:
- `passed=true` or only allowlisted mismatches.

## 4. Recommended Extensions

- Define an L2 semantic verifier for critical sheets:
  - normalize XML and compare key semantic projections (cells, merges, hyperlinks, validations)
- Add corruption/fuzz tests:
  - malformed XML parts
  - missing rels
  - duplicated relationship ids

