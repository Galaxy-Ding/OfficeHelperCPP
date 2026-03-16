# Word API (CRUD) Test Specification

Generated on: 2026-03-14 (Asia/Shanghai)

This project exposes Word editing primarily through JSON `operations` applied in `WriteWordFromJson`.

## 1. API Surface Under Test

- `OfficeHelperWrapper::AnalyzeWordToCanonicalJson(path)`
- `OfficeHelperWrapper::WriteWordFromJson(json, outputPath)`

## 2. Operation Types (Observed In Tests)

From `OfficeHelperCpp/tests/unit/test_word_roundtrip.cpp`:

- `set_paragraph_text`
  - inputs: `paragraph_index`, `text`
  - expected: paragraph content updated
- `replace_text`
  - inputs: `paragraph_index`, `find`, `replace`, `replace_all`
  - expected: target string replaced
- `insert_image`
  - inputs: `placeholder_text`, `remove_placeholder`, `image_path`, `width_emu`, `height_emu`
  - expected: image relationship created; image appears in document XML
- `set_table_cell_text`
  - inputs: `table_index`, `row_index`, `col_index`, `text`
  - expected: target cell text updated

## 3. Test Method

For each op:
- Positive:
  - apply op to a fixed asset
  - validate via ZIP part inspection and/or re-analysis semantic projection
- Negative:
  - invalid indices (0/negative/out-of-range)
  - missing required fields
  - invalid image path or unsupported image type

## 4. Acceptance Criteria

- Operations must be idempotent where appropriate (e.g. replace with no matches should not corrupt document).
- JSON errors must be explicit (return false or emit `error` field consistently).
- No crash/hang for malformed JSON; return a clear error payload.

## 5. Existing API Test Coverage (Function-Level Index)

Source: `OfficeHelperCpp/tests/unit/test_office_document_api.cpp`

Suggested case ids below are for documentation/reporting only.

| Suggested Case ID | Test Function | Type | Notes |
|---|---|---|---|
| API-WD-NEG-001 | `TestAnalyzeWordNegative` | Read negative | invalid/missing input should return error payload |
| API-WD-NEG-002 | `TestWriteWordNegative` | Write negative | invalid JSON / missing package should fail cleanly |
| API-WD-001 | `TestWordTc001BasicRead` | Read | basic canonical JSON extraction |
| API-WD-002 | `TestWordTc002StructureSummary` | Read | structure summary projection |
| API-WD-003 | `TestWordTc003HyperlinkDetection` | Read | hyperlink detection fields |
| API-WD-004 | `TestWordTc004ComplexFeatureFlags` | Read | complex feature flags (as implemented) |
| API-WD-005 | `TestWordTc005NoOpWrite` | Lossless/no-op | no-op restore behavior expectations |
| API-WD-WR-001 | `TestWriteWordOperations` | Write (ops) | apply JSON operations and verify parts |
| API-WD-WR-002 | `TestWriteWordComplexPartPreserve` | Write | preserve complex/unrelated parts |
| API-WD-WR-003 | `TestWriteWordRejectBrokenRelationships` | Write negative | reject broken rels / invalid package |
| API-WD-PATH-001 | `TestUnicodeUtf8Paths` | Path | unicode/utf8 path handling |
