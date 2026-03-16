#pragma once

#include <vector>
#include "models/json/paragraph_style_json_data.hpp"

namespace OfficeHelper {

struct TextStyleLevelsJsonData {
    std::vector<ParagraphStyleJsonData> level1;
    std::vector<ParagraphStyleJsonData> level2;
    std::vector<ParagraphStyleJsonData> level3;
    std::vector<ParagraphStyleJsonData> level4;
    std::vector<ParagraphStyleJsonData> level5;
    std::vector<ParagraphStyleJsonData> level6;
    std::vector<ParagraphStyleJsonData> level7;
    std::vector<ParagraphStyleJsonData> level8;
    std::vector<ParagraphStyleJsonData> level9;
};

} // namespace OfficeHelper

