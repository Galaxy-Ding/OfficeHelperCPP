#pragma once

#include <string>
#include <vector>

namespace OfficeHelper {

struct ExcelReadOptions {
    // "skeleton" (default) | "semantic_l1" | "semantic_l2" | "semantic_l3" | "semantic_l4" | "semantic_l5"
    // Current implementation supports: skeleton, semantic_l1, semantic_l2 (rules), semantic_l3 (tables), semantic_l4 (drawings/media),
    // semantic_l5 (charts/external links, minimal semantics).
    std::string profile = "skeleton";

    // If empty: include all sheets.
    // Items are sheet names from workbook.xml (e.g. "Sheet1").
    std::vector<std::string> include_sheets;

    // If empty: no range filter (read whole sheetData, sparse).
    // Example: "Sheet1!A1:C30"
    std::vector<std::string> include_ranges;

    // If true, resolve shared string indexes for t="s" into "value".
    bool resolve_shared_strings = true;

    // If true, evaluate formulas for cells without cached <v> values and emit computed "value".
    // NOTE: This is a best-effort evaluator (subset of Excel formulas). See docs/modify-action/06_requirements.md.
    bool evaluate_formulas = false;

    // Max number of cells parsed per sheet when semantic read is enabled (profile != "skeleton").
    // If <= 0, the reader uses its internal default.
    int max_cells_per_sheet = 200000;

    // If true, include a style summary (counts) in output; never expands the whole style table in S7-L1.
    bool include_style_table = false;
};

} // namespace OfficeHelper
