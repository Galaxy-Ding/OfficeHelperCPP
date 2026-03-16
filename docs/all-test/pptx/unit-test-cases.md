# PPTX Unit Test Case Set

Generated on: 2026-03-14 (Asia/Shanghai)

Source of truth (current implementation):
- `OfficeHelperCpp/tests/unit/test_pptx_roundtrip.cpp`
- `OfficeHelperCpp/tests/integration/test_integration.cpp` (lightweight API smoke)

## Cases

| Case ID | Test Function | Type | Input | Expected Output | Coverage |
|---|---|---|---|---|---|
| PP-RT-001 | `TestPptxCanonicalJsonRoundtripSemantic` | Format conversion + writeback | `test_ppt/*.pptx` (smallest file, ASCII temp copy) | `Analyze -> WriteFromJson(template=source) -> Analyze` yields equal simplified semantics per slide | Text/table semantics preserved; autoshape presence |

## Notes And Gaps

- This test intentionally compares “semantic signatures” rather than strict JSON diff:
  - IDs/relationship ids may change across writeback; signature ignores them.
- The signature also normalizes known reader/writer differences for text containers (e.g. textbox vs autoshape with text).
- Recommended future expansions:
  - add cases for pictures, group shapes, freeform paths if those fields are available in JSON
  - add L1 package verifier for PPTX (part-level sha256 + allowlist), similar to Excel L1 verify
