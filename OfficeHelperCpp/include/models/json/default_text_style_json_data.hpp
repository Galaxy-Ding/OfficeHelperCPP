#pragma once

#include <memory>
#include "models/json/text_style_levels_json_data.hpp"

namespace OfficeHelper {

struct DefaultTextStyleJsonData {
    int hasDefaultStyle = 0;
    std::unique_ptr<TextStyleLevelsJsonData> levels;
};

} // namespace OfficeHelper

