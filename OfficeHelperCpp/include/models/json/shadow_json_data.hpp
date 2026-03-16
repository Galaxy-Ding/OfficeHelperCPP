#pragma once

#include <string>

namespace OfficeHelper {

struct ShadowJsonData {
    int hasShadow = 0;
    std::string color;
    float opacity = 0.0f;
    float blur = 0.0f;
    float offsetX = 0.0f;
    float offsetY = 0.0f;
    float size = 0.0f;
    float transparency = 0.0f;
    int type = 0;
    int style = 0;
    std::string shadowType;
};

} // namespace OfficeHelper

