# Excel Unit Test Case Set

Generated on: 2026-03-14 (Asia/Shanghai)

Source of truth (current implementation):
- `OfficeHelperCpp/tests/unit/test_excel_json_read.cpp` (32 cases, L1-L5)
- `OfficeHelperCpp/tests/unit/test_excel_json_v0_roundtrip.cpp`
- `OfficeHelperCpp/tests/unit/test_excel_json_v0_sidecar_roundtrip.cpp`
- `OfficeHelperCpp/tests/unit/test_excel_writer_m4_ops.cpp`
- `OfficeHelperCpp/tests/unit/test_excel_verify_allowlist.cpp`
- `OfficeHelperCpp/tests/unit/test_office_document_api.cpp` (also contains Excel-related API cases)

## 1. Canonical JSON Read (L1-L5) Cases

The 32 printed case ids in `test_excel_json_read.cpp` are the primary unit-case registry.

Case ID naming rule:
- `EX-UT-L{level}-{seq}`

Expected mapping (high level):
- L1: cell semantics, sharedStrings, inlineStr, merges, styles basics
- L2: rule semantics (data validations, conditional formatting, hyperlinks)
- L3: table semantics (tableParts/table xml)
- L4: drawing semantics (charts/shapes if implemented)
- L5: extended semantics (workbook-level / cross-sheet / advanced)

For the exact per-case inputs/expected fields, treat the test source as the authoritative spec:
- Each case constructs a minimal XLSX package and asserts JSON structure/values.

### Case ID List (As Printed By Tests)

- Error/negative:
  - `EX-UT-ERR-001`
  - `EX-UT-ERR-002`
  - `EX-UT-ERR-003`
  - `EX-UT-ERR-004`
  - `EX-UT-ERR-005`
- L1:
  - `EX-UT-L1-001`
  - `EX-UT-L1-002`
  - `EX-UT-L1-003`
  - `EX-UT-L1-004`
  - `EX-UT-L1-005`
  - `EX-UT-L1-006`
  - `EX-UT-L1-007`
  - `EX-UT-L1-008`
- L2:
  - `EX-UT-L2-001`
  - `EX-UT-L2-002`
  - `EX-UT-L2-003`
  - `EX-UT-L2-004`
  - `EX-UT-L2-005`
  - `EX-UT-L2-006`
  - `EX-UT-L2-007`
- L3:
  - `EX-UT-L3-001`
  - `EX-UT-L3-002`
  - `EX-UT-L3-003`
  - `EX-UT-L3-004`
- L4:
  - `EX-UT-L4-001`
  - `EX-UT-L4-002`
  - `EX-UT-L4-003`
  - `EX-UT-L4-004`
- L5:
  - `EX-UT-L5-001`
  - `EX-UT-L5-002`
  - `EX-UT-L5-003`
  - `EX-UT-L5-004`

## 2. ExcelJsonV0 Roundtrip Cases

| Case ID | Test Function | Type | Input | Expected Output | Coverage |
|---|---|---|---|---|---|
| EX-V0-001 | `TestExcelJsonV0NoOpRoundtrip` | Lossless roundtrip (L1 verify) | minimal semantic-L1 XLSX generated in temp | `WriteExcelFromJson` creates output XLSX and `VerifyExcelRoundtripL1` returns `passed=true` | package-level roundtrip contract |

## 3. Writeback Ops (M4) Cases

| Case ID | Test Function | Type | Input | Expected Output | Coverage |
|---|---|---|---|---|---|
| EX-M4-001 | `TestExcelWriterM4RowColOps` | API/CRUD writeback | minimal XLSX + JSON operations | output `sheet1.xml` reflects row/col changes, set_cell_value/formula/style, mergeCell | row/col/cell/merge mutations |

## 4. Allowlist Verification Cases

`test_excel_verify_allowlist.cpp` defines allowlist rules coverage for `VerifyExcelRoundtripL1WithAllowlist`.

## 5. Notes And Gaps

- Some integration coverage relies on `test_excel/*.xlsx` real files; keep that asset set curated and stable.
- For strict “no content loss” definitions beyond L1, define L2/L3 verifiers:
  - XML canonicalization + stable comparisons (ignoring known volatile parts) for deeper semantic equality.
