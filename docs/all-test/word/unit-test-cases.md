# Word Unit Test Case Set

Generated on: 2026-03-14 (Asia/Shanghai)

Source of truth (current implementation):
- `OfficeHelperCpp/tests/unit/test_word_roundtrip.cpp`

## Cases

| Case ID | Test Function | Type | Input | Expected Output | Coverage |
|---|---|---|---|---|---|
| WD-RT-001 | `TestDocxUnicodePathRead` | Format conversion (read) | `test_word/*.docx` (unicode filename) | `AnalyzeWordToCanonicalJson` returns valid JSON without `error` | Unicode path compatibility |
| WD-RT-002 | `TestDocxRoundTripExactBytes` | Lossless roundtrip | `test_word/*.docx` (ASCII temp copy) | `WriteWordFromJson` emits a byte-identical `.docx` when JSON includes `package.docx_bytes_base64` and no ops | Strong “no content loss” guarantee |
| WD-RT-003 | `TestDocxRoundTripWithOperationPatch` | API/CRUD-like ops | base `.docx` + JSON `operations` | output `.docx` includes updated paragraph text, image relationship + inline, and updated table cell; re-analysis semantic shows image/table updates | Text/table/image patch correctness |

## Notes And Gaps

- Current Word tests are deterministic and do not require Microsoft Office.
- Suggested extensions:
  - invalid JSON payloads and missing package data
  - boundary indices (paragraph_index/table_index out of range)
  - multiple operations ordering and replace_all behavior

