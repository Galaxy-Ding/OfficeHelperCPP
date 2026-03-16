# PPTX Test Plan

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Scope

In scope:
- `pptx -> canonical JSON` extraction
- `pptx <- canonical JSON` writing based on a template PPTX
- Simple element semantics:
  - text runs (content + basic font attributes)
  - tables (cell text; structure where exposed in JSON)
  - autoshapes and basic shape metadata

Out of scope (for now):
- strict byte-identical restore (PPTX writer may normalize parts)
- advanced media (audio/video), animations, SmartArt, charts

## 2. Test Strategy

- Unit tests (deterministic):
  - Use small assets from `test_ppt/*.pptx` and operate on an ASCII temp copy.
  - `Analyze -> WriteFromJson(template=source) -> Analyze` and compare simplified semantics.
- Regression:
  - Keep multiple representative assets:
    - textbox-heavy (font variations)
    - table-heavy
    - group shapes
    - autoshape/line

## 3. Entry Points Under Test

- `OfficeHelperWrapper::AnalyzePowerPointToCanonicalJson(path)`
- `OfficeHelperWrapper::WritePowerPointFromJson(templatePath, json, outputPath)`

