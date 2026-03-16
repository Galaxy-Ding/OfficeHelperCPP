#pragma once

#include <string>
#include "models/json/text_run_json_data.hpp"

namespace OfficeHelper {

struct TableCellJsonData {
    std::string text;
    std::string font;
    float fontSize = 0.0f;
    std::string fontColor;
    int fontBold = 0;
    int fontItalic = 0;
    int fontUnderline = 0;
    int fontStrikethrough = 0;
    
    // 合并信息
    int rowSpan = 1;
    int colSpan = 1;
    
    // 对齐方式
    std::string horizontalAlignment;
    std::string verticalAlignment;
};

} // namespace OfficeHelper

