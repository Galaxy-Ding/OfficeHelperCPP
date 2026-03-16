#pragma once

#include <string>
#include <vector>
#include <cstdint>
#include "models/json/text_style_levels_json_data.hpp"
#include "models/json/background_json_data.hpp"

namespace OfficeHelper {

struct SlideMasterStyleJsonData {
    uint32_t masterId = 0;
    std::string masterName;
    TextStyleLevelsJsonData titleStyle;
    TextStyleLevelsJsonData bodyStyle;
    TextStyleLevelsJsonData otherStyle;
    std::unique_ptr<BackgroundJsonData> background;
};

} // namespace OfficeHelper

