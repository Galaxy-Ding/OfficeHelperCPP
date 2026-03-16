# PPTX Lossless Conversion Validation

Generated on: 2026-03-14 (Asia/Shanghai)

## 1. Definition Options For "Lossless" (PPTX)

PPTX is a ZIP package of many XML parts. “Lossless” can be defined at different strictness levels:

1. Byte-identical `.pptx` restore (strictest)
   - Usually difficult if the writer normalizes XML and ZIP ordering.
2. Package-part equivalence (recommended practical strictness)
   - Compare the set of parts and their `sha256` hashes.
   - Use an allowlist for known volatile parts (timestamps, generator metadata).
3. Semantic equivalence (current implemented test)
   - Compare extracted semantic projections:
     - slide count, shape types
     - text runs content and key font attributes
     - table cell text

## 2. Current Verification In Repo

Current unit test:
- `PP-RT-001` compares “semantic signatures” before/after roundtrip:
  - ignores ids and ordering differences
  - focuses on supported simple elements

## 3. Recommended Next Step: PPTX L1 Part Verifier

Implement a PPTX analog of Excel L1 verifier:
- Unzip both packages
- Build a map: `part_path -> sha256(bytes)`
- Compare missing/extra/mismatched parts
- Add an allowlist mechanism to ignore expected differences

Acceptance:
- for no-op roundtrip: `passed=true` (or only allowlisted deltas)

This will align PPTX with the project’s “lossless” story more rigorously than pure semantic compare.

