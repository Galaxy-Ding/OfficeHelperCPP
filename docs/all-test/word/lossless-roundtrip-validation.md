# Word Lossless Conversion Validation

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Definition Of "Lossless" (Word)

Primary acceptance criterion:
- `docx -> JSON -> docx` must be byte-identical when no write operations are requested.

Rationale:
- Office OpenXML packaging contains many parts; a byte-identical restore is the strongest proof of no information loss.

## 2. Current Implementation Strategy

The current Word pipeline supports a strict lossless mode:

- In `AnalyzeWordToCanonicalJson`, JSON includes:
  - `format_version = "docx_roundtrip_v1"`
  - `package.docx_bytes_base64` (base64 of original `.docx` file bytes)
- In `WriteWordFromJson`:
  - If `package.docx_bytes_base64` exists and `operations` is absent/empty:
    - decode bytes and write to output directly (no-op restore)
  - If `operations` exist:
    - apply minimal ZIP part patches and then write

## 3. Verification Method

### 3.1 No-Op Restore (Strict)

Procedure:
1. Pick an input `.docx` asset from `test_word/`.
2. Call `AnalyzeWordToCanonicalJson` to get JSON with `docx_bytes_base64`.
3. Call `WriteWordFromJson` with the same JSON and an output path.
4. Compare input bytes and output bytes (exact match).

Acceptance:
- input bytes == output bytes

Covered by:
- `WD-RT-002` in `OfficeHelperCppTest_WordRoundTrip`.

### 3.2 Patch Restore (Semantic + Part-Level)

Because patching changes content, byte-identical equality is not expected.

Procedure (current tests):
1. Apply `operations` including paragraph text, replace_text, insert_image, set_table_cell_text.
2. Inspect key parts inside the output ZIP:
  - `word/document.xml` contains expected tokens (updated text, image placeholders removed)
  - `word/_rels/document.xml.rels` has image relationship
3. Re-analyze output `.docx` and validate semantic projections (image count, table cell content).

Acceptance:
- expected semantic changes are present; unrelated content is not removed.

Covered by:
- `WD-RT-003`.

