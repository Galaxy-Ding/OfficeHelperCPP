# Code Archiving And Documentation Structure

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. High-Level Architecture (Modules)

Primary project: `OfficeHelperCpp/` (CMake, C++17).

### 1.1 Module Layout (By Folder)

- `OfficeHelperCpp/include/api/`
  - Public entrypoints for external callers (read/write/utility wrapper).
- `OfficeHelperCpp/include/core/`
  - PPTX OpenXML readers/writers, converters, validators.
- `OfficeHelperCpp/include/elements/` and `OfficeHelperCpp/include/components/`
  - Element model (textbox/table/autoshape/group/etc.) + reusable style components (fill/line/text/shadow/position).
- `OfficeHelperCpp/include/models/`
  - Cross-format model structs and JSON model structs.
- `OfficeHelperCpp/include/utils/`
  - Common utilities (zip, sha256, base64, file I/O, path compatibility, logging).
- `OfficeHelperCpp/src/**`
  - Implementations mirroring the include tree.
- `OfficeHelperCpp/tests/**`
  - Unit and integration test executables.
- `test_word/`, `test_excel/`, `test_ppt/`
  - Real office documents and JSON artifacts used for regression tests.

### 1.2 Key Call Chains (Conversion + API)

PowerPoint (PPTX):
- `OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson`
  - `PowerPointReader::Load` -> `PresentationReader::ReadPresentation` -> `JsonConverter::ConvertToJson`
- `OfficeHelperWrapper::WritePowerPointFromJson(template, json, output)`
  - `PowerPointWriter::OpenFromTemplate` -> `JsonToVstoConverter::ParseJson` -> `OpenXmlPowerPointWriter::WriteFromJsonData` -> `SaveAs`

Word (DOCX):
- `OfficeHelperWrapper::AnalyzeWordToCanonicalJson`
  - `WordReader::Load` -> build JSON including `package.docx_bytes_base64` and semantic projections.
- `OfficeHelperWrapper::WriteWordFromJson(json, output)`
  - If `package.docx_bytes_base64` exists and `operations` is empty:
    - emit original bytes (byte-identical no-op restore)
  - Else:
    - apply minimal ZIP part patches per `operations` and write back.

Excel (XLSX):
- `OfficeHelperWrapper::AnalyzeExcelToCanonicalJson(file, options)`
  - `ExcelReader::Load` (profile-driven semantic extraction) -> JSON output.
- `OfficeHelperWrapper::AnalyzeExcelToExcelJsonV0(file, options)`
  - v0 export aligned to `docs/excel-db/schema` and includes `package.parts` for roundtrip.
- `OfficeHelperWrapper::WriteExcelFromJson(json, output)`
  - write-back operations and/or JSON-defined package parts.
- `OfficeHelperWrapper::VerifyExcelRoundtripL1(original, roundtrip)`
  - part-level hash comparison with optional allowlist.

## 2. Suggested Documentation Directory Structure

Current testing docs root (added): `docs/all-test/`

Recommended structure (keep format docs separate, with shared standards at root):

- `docs/all-test/README.md`
- `docs/all-test/existing-test-analysis-report.md`
- `docs/all-test/code-archiving-and-doc-structure.md`
- `docs/all-test/open-source-test-tools-research.md`
- `docs/all-test/common/`
  - `unit-test-style-guide.md` (coding standard for tests, failure output conventions)
  - `test-data-management.md` (asset naming, mutation rules, minimal assets)
- `docs/all-test/word/`
  - `test-plan.md`
  - `unit-test-cases.md`
  - `lossless-roundtrip-validation.md`
  - `api-test-spec.md`
- `docs/all-test/excel/` (same 4 docs)
- `docs/all-test/pptx/` (same 4 docs)

## 3. Dependency Graph (At Module Level)

```mermaid
flowchart LR
  API["api (OfficeHelperWrapper, Readers, Writers)"] --> CORE["core (OpenXML readers/writers, converters, validators)"]
  API --> UTILS["utils (zip/base64/sha256/file/path/log)"]
  CORE --> MODELS["models (info + json structs)"]
  CORE --> ELEMENTS["elements/components (shape & style model)"]
  ELEMENTS --> MODELS
  API --> MODELS
  TESTS["tests (unit/integration)"] --> API
  TESTS --> UTILS
```

## 4. Core Function Index (Starter Set)

This index is meant to be “where to start reading” rather than an exhaustive list.

- API surface:
  - `OfficeHelperCpp/include/api/office_helper_wrapper.hpp`
  - `OfficeHelperCpp/include/api/powerpoint_reader.hpp`
  - `OfficeHelperCpp/include/api/powerpoint_writer.hpp`
  - `OfficeHelperCpp/include/api/word_reader.hpp`
  - `OfficeHelperCpp/include/api/word_writer.hpp`
  - `OfficeHelperCpp/include/api/excel_reader.hpp`
  - `OfficeHelperCpp/include/api/excel_writer.hpp`
- PPTX OpenXML core:
  - `OfficeHelperCpp/include/core/readers/presentation_reader.hpp`
  - `OfficeHelperCpp/include/core/readers/slide_reader.hpp`
  - `OfficeHelperCpp/include/core/writers/openxml_powerpoint_writer.hpp`
  - `OfficeHelperCpp/include/core/converters/json_converter.hpp`
  - `OfficeHelperCpp/include/core/converters/json_to_vsto_converter.hpp`
- Validation:
  - `OfficeHelperCpp/include/core/validators/json_diff_validator.hpp`
- Utilities (test-critical):
  - `OfficeHelperCpp/include/utils/zip_archive.hpp`
  - `OfficeHelperCpp/include/utils/zip_archive_writer.hpp`
  - `OfficeHelperCpp/include/utils/sha256.hpp`
  - `OfficeHelperCpp/include/utils/base64.hpp`
  - `OfficeHelperCpp/include/utils/file_io.hpp`

