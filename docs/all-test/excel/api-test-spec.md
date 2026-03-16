# Excel API (CRUD) Test Specification

Generated on: 2026-03-14 (Asia/Shanghai)

Excel “CRUD API” in this repo is implemented as:
- read APIs that analyze XLSX into JSON (canonical or v0)
- write APIs that apply JSON operations and/or package-part writeback into XLSX
- verification APIs for roundtrip equivalence (L1 + allowlist)

## 1. API Surface Under Test

- Read:
  - `OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(path, options?)`
  - `OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(path, options?)`
- Write:
  - `OfficeHelperWrapper::WriteExcelFromJson(json, outPath)`
  - `OfficeHelperWrapper::WriteExcelFromJsonFile(jsonPath, outPath)`
- Verify:
  - `OfficeHelperWrapper::VerifyExcelRoundtripL1(original, roundtrip)`
  - `OfficeHelperWrapper::VerifyExcelRoundtripL1WithAllowlist(original, roundtrip, rulesJson)`

## 2. CRUD-Style Operation Coverage (Observed)

From `test_excel_writer_m4_ops.cpp` and `test_office_document_api.cpp`:

- Row/col ops:
  - `set_row` (height/hidden)
  - `set_col` (width/hidden)
- Cell ops:
  - `set_cell_value` (string/number)
  - `set_cell_formula` (formula + cached_value)
  - `set_cell_style` (style id)
- Merge ops:
  - `set_merge` add/remove a merged range

## 3. Test Method

- Writer correctness:
  - inspect `xl/worksheets/sheet*.xml` for mutated tags/attributes
  - ensure output file is valid ZIP and required parts exist
- Read-after-write:
  - re-analyze output and validate semantic JSON projections
- Negative cases:
  - invalid sheet index
  - invalid cell reference `A0`, `1A`, empty string
  - invalid merge range format

## 4. Acceptance Criteria

- Operations must not corrupt the XLSX package.
- Mutations must be localized to intended parts (no unexpected part deletion).
- Verifier reports must be actionable (list missing/extra/mismatched parts).

## 5. Existing API Test Coverage (Function-Level Index)

Source: `OfficeHelperCpp/tests/unit/test_office_document_api.cpp`

These functions are treated as test cases (1+ assertions each). Suggested case ids below are for documentation/reporting only (the current C++ test executable is not emitting them yet).

| Suggested Case ID | Test Function | Type | Notes |
|---|---|---|---|
| API-EX-NEG-001 | `TestAnalyzeExcelNegative` | Read negative | invalid/missing input should return error payload |
| API-EX-NEG-002 | `TestWriteExcelNegative` | Write negative | invalid JSON / missing source should fail cleanly |
| API-EX-001 | `TestExcelTc001BasicRead` | Read | basic canonical JSON extraction |
| API-EX-002 | `TestExcelTc002MultiSheetStructure` | Read | multi-sheet structure projection |
| API-EX-003 | `TestExcelTc003FormulaDetection` | Read | formula detection fields |
| API-EX-004 | `TestExcelTc004ValidationAndConditionalFormatting` | Read | validations + conditional formatting |
| API-EX-005 | `TestExcelTc005ChartsAndDrawings` | Read | chart/drawing detection (as implemented) |
| API-EX-006 | `TestExcelTc006ExternalLinkDetection` | Read | external link detection |
| API-EX-007 | `TestExcelTc007NoOpWrite` | Roundtrip | no-op write should preserve package (within verifier rules) |
| API-EX-013 | `TestExcelTc013DefaultProfileBehavior` | Read | default profile behavior |
| API-EX-014 | `TestExcelTc014SemanticL1CellsWithRange` | Read | L1 semantic cells + range |
| API-EX-018 | `TestExcelTc018_019_020SemanticL2Rules` | Read | L2 semantic rules |
| API-EX-021 | `TestExcelTc021SemanticL3Tables` | Read | L3 tables |
| API-EX-022 | `TestExcelTc022SemanticL4Drawings` | Read | L4 drawings |
| API-EX-023 | `TestExcelTc023SemanticL5Charts` | Read | L5 charts |
| API-EX-024 | `TestExcelTc024SemanticL5ExternalLinks` | Read | L5 external links |
| API-EX-025 | `TestExcelTc025SemanticDegradeStrategy` | Read | degrade/fallback strategy |
| API-EX-026 | `TestExcelTc026MaxCellsPerSheetTruncation` | Read | boundary truncation limits |
| API-EX-WR-001 | `TestWriteExcelOperations` | Write (ops) | apply JSON operations and verify parts |
| API-EX-WR-002 | `TestWriteExcelComplexPartPreserve` | Write | preserve complex/unrelated parts |
| API-EX-WR-003 | `TestWriteExcelRejectBrokenRelationships` | Write negative | reject broken rels / invalid package |
| API-EX-PATH-001 | `TestUnicodeUtf8Paths` | Path | unicode/utf8 path handling |
