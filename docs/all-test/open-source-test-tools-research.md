# Open-Source Test Tools Research (CPP/C)

Generated on: 2026-03-14 (Asia/Shanghai)

This repository is a C++17 + CMake project that processes Office OpenXML packages (`.docx/.xlsx/.pptx`) and exposes read/write/verify APIs. The testing toolchain needs to support:

- Batch execution (all tests in one command)
- Detailed, structured reporting (machine-readable + human-readable)
- “Lossless” validation strategies for ZIP-based document formats
- Memory/correctness checking (leaks, UAF, UB)

## 1. Unit Test Framework Options

### 1.1 Catch2 (C++)

- Pros:
  - Single-header style in v2; modular in v3, still easy to integrate
  - Multiple reporters including JUnit XML (good for CI artifacts)
  - Nice assertion ergonomics
- Cons:
  - Migration effort if current tests are written as ad-hoc executables

Reference:
- Catch2 repository and docs: https://github.com/catchorg/Catch2

### 1.2 GoogleTest (C++)

- Pros:
  - Widely adopted, good tooling ecosystem
  - Built-in XML output via `--gtest_output=xml:...` (JUnit-style)
  - Familiar to many C++ teams
- Cons:
  - Slightly heavier integration than header-only frameworks

Reference:
- GoogleTest repository: https://github.com/google/googletest

### 1.3 doctest (C++)

- Pros:
  - Header-only, minimal friction to add
  - Fast compile times compared to heavier frameworks
  - Can emit JUnit XML (useful for CI)
- Cons:
  - Smaller ecosystem than GoogleTest/Catch2

Reference:
- doctest repository: https://github.com/doctest/doctest

## 2. Batch Runner + Reporting

### 2.1 CTest (CMake)

- Use `add_test()` to register executables, then run `ctest` for batch execution.
- Produces console summaries and can integrate with CI systems.

Reference:
- CMake `ctest` documentation: https://cmake.org/cmake/help/latest/manual/ctest.1.html

### 2.2 JUnit XML Output (Recommended)

If the project migrates tests to Catch2/GoogleTest/doctest (or wraps the internal framework), JUnit XML becomes the “standard interchange”:
- CI can show failing test cases and link logs
- report generators can aggregate by suite/category

Current repo status:
- Uses an internal minimal style: one `.cpp` -> one test executable.
- This workspace adds `scripts/run_all_tests.ps1` to batch-run executables and generate `docs/all-test/test-report-YYYYMMDD-HHMMSS.md`.

## 3. Office Document Validation Tooling

Office documents are ZIP packages of many XML parts. “Lossless” can be validated at different strictness levels.

### 3.1 ZIP / Part-Level Verification

Recommended for `.xlsx/.pptx` (pragmatic strictness):
- Compare the set of package parts (paths) and the hash of each part (e.g. SHA-256).
- Use allowlists for expected volatile parts (generator metadata, timestamps).

This repo already has:
- Excel L1 verifier: `VerifyExcelRoundtripL1` / `VerifyExcelRoundtripL1WithAllowlist`.

Recommendation:
- Implement the same L1 verifier approach for PPTX and Word (when not using byte-identical restore).

### 3.2 XML Canonicalization + Diff

Useful when you need a “semantic” diff:
- Normalize XML (namespace handling, whitespace, attribute ordering if applicable)
- Compare key parts (document.xml, sheet*.xml, slide*.xml, rels)

Candidate tooling:
- `xmllint` (libxml2) or `xmlstarlet` in CI for canonicalization/diff steps.

### 3.3 OpenXML Higher-Level Comparers (Non-C++)

For deep Office-format comparisons, it can be pragmatic to validate using mature non-C++ tools as an oracle in CI:
- Open-Xml-PowerTools (C#) offers document comparison utilities (commonly used for DOCX).

Reference:
- Open-Xml-PowerTools repository: https://github.com/OpenXmlDev/Open-Xml-PowerTools

## 4. Memory/Undefined-Behavior Tooling

### 4.1 Sanitizers (Clang/LLVM toolchain)

- AddressSanitizer (ASan): detects UAF, heap-buffer-overflow, stack-buffer-overflow
- UndefinedBehaviorSanitizer (UBSan): detects many UB classes
- libFuzzer: coverage-guided fuzzing

References:
- Sanitizers docs: https://clang.llvm.org/docs/UndefinedBehaviorSanitizer.html
- libFuzzer docs: https://llvm.org/docs/LibFuzzer.html

### 4.2 Dr. Memory (Windows)

- Dynamic instrumentation tool that can detect memory issues on Windows.

Reference:
- Dr. Memory repository: https://github.com/DynamoRIO/drmemory

## 5. Coverage Tooling (Windows-Friendly)

### OpenCppCoverage

- Open-source coverage tool for Visual C++ projects on Windows.
- Can export coverage reports (XML, HTML).

Reference:
- OpenCppCoverage repository: https://github.com/OpenCppCoverage/OpenCppCoverage

## 6. Standards Checklist To Align With

### 6.1 File Format Standards

For Office OpenXML:
- ECMA-376 (Office Open XML File Formats)
  - Part 1: Fundamentals and Markup Language Reference
  - Part 2: Open Packaging Conventions (OPC)

References:
- ECMA-376 overview: https://ecma-international.org/publications-and-standards/standards/ecma-376/
- ECMA-376 Part 2 (OPC): https://ecma-international.org/publications-and-standards/standards/ecma-376/

ISO/IEC 29500 also exists as the international standard for OOXML.

Reference:
- ISO/IEC 29500 description (ISO): https://www.iso.org/standard/71691.html

### 6.2 API Test Standards (Pragmatic)

For a library-style CRUD API (not necessarily HTTP), define:
- Input validation rules (required fields, type constraints)
- Error contract (return false vs JSON `{error:...}`; no crashes on malformed input)
- Idempotency expectations (no-op operations must not mutate package)
- Boundary behavior (empty document, single-element document, max sizes)
- Determinism (same input yields same canonical JSON within defined tolerances)

## 7. Recommended Toolchain组合 (For This Repo)

Minimal change (keep current tests):
- Continue using the current per-exe unit/integration tests.
- Keep `scripts/run_all_tests.ps1` as the one-click runner and Markdown report generator.
- Add:
  - PPTX L1 verifier (part-hash + allowlist) to strengthen the “lossless” story for PPTX.
  - OpenCppCoverage in Windows CI for coverage reporting.
  - DrMemory or Clang ASan builds for memory regression checks.

Medium change (recommended if CI integration is important):
- Migrate to Catch2 or GoogleTest and emit JUnit XML:
  - register tests with CTest
  - let CI aggregate failures by test case id automatically

