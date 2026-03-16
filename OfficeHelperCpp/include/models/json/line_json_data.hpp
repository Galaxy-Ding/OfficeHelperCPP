#pragma once

#include <string>

namespace OfficeHelper {

struct LineJsonData {
    int hasOutline = 0;
    std::string color;
    float width = 0.0f;
    std::string schemeColor;
};

} // namespace OfficeHelper

