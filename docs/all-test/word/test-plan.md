# Word Test Plan

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Scope

In scope:
- `docx <-> JSON` conversion (canonical JSON + roundtrip JSON packaging)
- Lossless restoration strategy for Word:
  - byte-identical restore via `package.docx_bytes_base64` when operations are empty
  - minimal patch write-back when `operations` exist
- Simple elements:
  - text (runs, unicode)
  - tables (cells)
  - images insertion by placeholder (as implemented)
- Word CRUD-style operations exposed via JSON operations

Out of scope (for now):
- full OpenXML fidelity diff for all Word parts
- complex features (comments, tracked changes, charts, equations)

## 2. Test Strategy

- Unit tests (fast, deterministic):
  - Use `test_word/*.docx` as fixed assets.
  - Verify byte-identical restore for no-op path.
  - Verify operation patch correctness by inspecting patched parts (`word/document.xml`, rels) and re-analysis semantic projections.
- Negative/edge tests:
  - empty JSON / invalid JSON
  - missing base package (`source_file` missing and `docx_bytes_base64` missing)
  - invalid paragraph/table indices
  - invalid/missing image file path
- Regression:
  - Keep at least one “small” and one “unicode-path” asset in `test_word/`.

## 3. Entry Points Under Test

- `OfficeHelperWrapper::AnalyzeWordToCanonicalJson(file)`
- `OfficeHelperWrapper::WriteWordFromJson(json, outDocx)`
- Supporting behavior in:
  - `WordReader` and `WordWriter`

## 4. Schedule (Suggested)

- Day 1: baseline roundtrip + ops patch cases
- Day 2: expand negative/boundary cases + multi-asset regression set
- Day 3: integrate into one-click runner + add stable report requirements

