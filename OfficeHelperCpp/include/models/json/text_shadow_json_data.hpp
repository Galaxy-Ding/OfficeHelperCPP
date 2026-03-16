#pragma once

#include <string>

namespace OfficeHelper {

struct TextShadowJsonData {
    std::string color;
    float blur = 0.0f;
    float offsetX = 0.0f;
    float offsetY = 0.0f;
    float angle = 0.0f;
    float distance = 0.0f;
};

} // namespace OfficeHelper

