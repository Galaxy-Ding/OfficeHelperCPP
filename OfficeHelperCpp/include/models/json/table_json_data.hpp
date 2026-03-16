#pragma once

#include <string>
#include <vector>
#include "models/json/table_cell_json_data.hpp"

namespace OfficeHelper {

struct TableJsonData {
    int rows = 0;
    int columns = 0;
    std::vector<std::vector<TableCellJsonData>> cells;
    std::string style;
    int level = 0;
    
    int hasHeaderRow = 0;
    int headerRowIndex = -1;
    int firstColumnHighlighted = 0;
    int lastColumnHighlighted = 0;
    int headerRowHighlighted = 0;
    int lastRowHighlighted = 0;
    int hasHorizontalBanding = 0;
    int hasVerticalBanding = 0;
};

} // namespace OfficeHelper

