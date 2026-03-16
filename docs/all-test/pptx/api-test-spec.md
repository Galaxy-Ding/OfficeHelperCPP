# PPTX API (CRUD) Test Specification

Generated on: 2026-03-14 (Asia/Shanghai)

In this repo, PPTX “CRUD” is represented by:
- Read: PPTX OpenXML parse into canonical JSON
- Write: render canonical JSON back into a PPTX using an existing PPTX template

## 1. API Surface Under Test

- `OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(path)`
- `OfficeHelperWrapper::AnalyzePowerPointToCanonicalCompatJson(path, options)`
- `OfficeHelperWrapper::WritePowerPointFromJson(templatePath, json, outputPath)`

## 2. Test Method

- Positive:
  - Analyze a stable asset in `test_ppt/`
  - Write back using the same asset as `templatePath`
  - Re-analyze and compare semantic projections (text, tables, shapes)
- Negative:
  - empty paths and missing template
  - invalid JSON (missing `content_slides`, wrong types)
  - unsupported shapes/features should not crash; should be skipped or reported

## 3. Acceptance Criteria

- Writer must produce a valid PPTX (ZIP opens; required core parts exist).
- Supported simple element semantics must be preserved.
- Errors must be explicit and actionable (no silent corruption).

