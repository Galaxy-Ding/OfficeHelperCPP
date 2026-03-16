#pragma once

#include <string>
#include "models/json/fill_json_data.hpp"

namespace OfficeHelper {

struct BackgroundJsonData {
    std::string fillType;  // "solid", "gradient", "picture", "none"
    std::unique_ptr<FillJsonData> fill;
};

} // namespace OfficeHelper

