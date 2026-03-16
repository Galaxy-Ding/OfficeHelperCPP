# Existing Test Analysis Report

Scope: `d:\myProject_CPlusPlus\OfficeHelperCPlusPlus` (OfficeHelperCpp CMake project).

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Current Test Inventory

### 1.1 Test Source Locations

- Unit tests: `OfficeHelperCpp/tests/unit/*.cpp`
- Integration tests: `OfficeHelperCpp/tests/integration/*.cpp`
- Test assets:
  - Word: `test_word/*.docx` (+ some `.json` artifacts)
  - Excel: `test_excel/*.xlsx` (+ some `.json` artifacts)
  - PPTX: `test_ppt/*.pptx` (+ many `.json` artifacts)

### 1.2 Build/Test Model

- The project uses a simple internal test style (no external gtest by default): each test `.cpp` builds into its own executable, and `main()` runs all test functions in that file.
- CMake option: `BUILD_TESTS` (default `ON`).

### 1.3 Test Executables (Observed/Defined)

Typical outputs under: `OfficeHelperCpp/build_*/bin/<Config>/`

- Unit/Utils
  - `OfficeHelperCppTest_Main`
  - `OfficeHelperCppTest_UnitConverter`
  - `OfficeHelperCppTest_ColorHelper`
  - `OfficeHelperCppTest_ColorInfo`
  - `OfficeHelperCppTest_Logger`
  - `OfficeHelperCppTest_Base64`
  - `OfficeHelperCppTest_Sha256`
  - `OfficeHelperCppTest_ZipArchive`
  - `OfficeHelperCppTest_LineCoordinates`
- Word
  - `OfficeHelperCppTest_WordRoundTrip`
- Excel
  - `OfficeHelperCppTest_ExcelJsonRead`
  - `OfficeHelperCppTest_ExcelJsonV0Roundtrip`
  - `OfficeHelperCppTest_ExcelJsonV0SidecarRoundtrip`
  - `OfficeHelperCppTest_ExcelWriterM4Ops`
  - `OfficeHelperCppTest_ExcelL1Allowlist`
  - `OfficeHelperCppTest_ExcelJsonIntegration`
- API
  - `OfficeHelperCppTest_OfficeDocumentApi`
- Integration
  - `OfficeHelperCppIntegrationTests`

## 2. Coverage Assessment (Against Target Requirements)

Target requirements:
- Lossless bidirectional conversion: `pptx/word/excel <-> JSON`
- Supported elements focus: text, table, free shapes (simple)
- CRUD APIs for each format

### 2.1 Lossless Roundtrip Validation

- Word:
  - `OfficeHelperCppTest_WordRoundTrip` includes an exact-byte restore case:
    - JSON payload includes `package.docx_bytes_base64`
    - `WriteWordFromJson` can emit original bytes (no-op) to achieve byte-identical `.docx`.
  - This is the strongest lossless proof currently in the repo for Word.

- Excel:
  - `OfficeHelperCppTest_ExcelJsonV0Roundtrip` validates “export -> write -> L1 verify”.
  - `VerifyExcelRoundtripL1` computes per-part hashes and compares original vs roundtrip; can be extended via allowlist rules.
  - This provides a practical, deterministic lossless strategy at “package part level” (L1).

- PPTX:
  - Previously, only `OfficeHelperCppIntegrationTests` exercised `AnalyzePowerPoint` (and skipped write).
  - Gap: no deterministic roundtrip test existed to validate `pptx -> json -> pptx` preserves simple element semantics.
  - Mitigation added in this workspace:
    - `OfficeHelperCppTest_PptxRoundTrip` (semantic compare of shapes/text/table cell text).

### 2.2 CRUD API Coverage

- Word/Excel API:
  - `OfficeHelperCppTest_OfficeDocumentApi` covers multiple API usage patterns and validates outputs using re-analysis and zip part inspection.
  - `OfficeHelperCppTest_ExcelWriterM4Ops` covers “writeback operations” (row/col/cell edits/merge).

- PPTX API:
  - `OfficeHelperCppIntegrationTests` calls `AnalyzePowerPoint*` but does not validate write operations.
  - `OfficeHelperCppTest_PptxRoundTrip` covers write via `OfficeHelperWrapper::WritePowerPointFromJson`.

### 2.3 Supported Simple Elements Coverage

- Text:
  - Word: paragraph set/replace, unicode path read; PPTX: text run semantics in roundtrip test; Excel: shared strings/inline strings/formula.
- Table:
  - Word: set table cell text + semantic tables projection.
  - Excel: merge cells and table parts in API tests; L3 table in `test_office_document_api.cpp` helpers.
  - PPTX: semantic extraction includes table cell text when present in JSON.
- Free shapes / autoshape:
  - PPTX: JSON includes `autoshape` types in assets and is validated by PPTX semantic roundtrip.

## 3. Unit Test Case Count Check

This section is based on scanning test sources for functions named `Test*()` and/or printed case ids.

- `OfficeHelperCpp/tests/unit/test_excel_json_read.cpp`
  - 32 printed case ids (`[EX-...]`), generally mapped to L1-L5 semantics described under `docs/test_excel_tips`.
- `OfficeHelperCpp/tests/unit/test_office_document_api.cpp`
  - 32 test functions (`Test*`), covering Excel/Word analyze/write and operation behavior.
- Word roundtrip (`test_word_roundtrip.cpp`)
  - 3 test functions: unicode-path read, byte-identical restore, operation patch.
- ExcelJsonV0 roundtrip (`test_excel_json_v0_roundtrip.cpp`)
  - 1 test function with one roundtrip case.

Gaps / risks:
- A few older unit tests still use `assert()` directly (e.g. `test_zip_archive.cpp`), which can be compiled out in Release builds.
- Most tests are “fail-fast” per executable: one failing case stops the rest in that file.
  - This reduces the amount of failure detail captured per run and weakens reporting granularity.

## 4. Major Gaps And Improvement Backlog

- PPTX lossless definition is currently “semantic” rather than byte-identical:
  - For strict “100% lossless”, define and implement a PPTX package-level L1 verifier similar to Excel (`sha256` per part + allowlist for expected volatile parts).
- Increase deterministic coverage for:
  - PPTX tables and pictures in roundtrip test (assets exist but current semantic extractor is minimal).
  - API boundary negative tests (invalid JSON, invalid indices, empty docs, missing template part).
- Replace remaining `assert()` in tests with `OH_REQUIRE`-style hard failures to keep Release test coverage meaningful.

