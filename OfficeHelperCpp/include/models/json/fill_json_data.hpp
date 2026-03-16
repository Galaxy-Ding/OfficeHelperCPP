#pragma once

#include <string>
#include <vector>
#include "models/json/color_transform_json_data.hpp"
#include "models/json/rect_json_data.hpp"

namespace OfficeHelper {

struct GradientStopJsonData {
    float position = 0.0f;
    std::string color;
    std::string schemeColor;
    std::string originalHex;
    std::unique_ptr<ColorTransformJsonData> colorTransforms;
};

struct FillJsonData {
    int hasFill = 0;
    std::string color;
    float opacity = 0.0f;
    std::string schemeColor;
    std::unique_ptr<ColorTransformJsonData> colorTransforms;
    
    std::string fillType;  // "solid", "gradient", "pattern", "picture", "none"
    std::string originalHex;
    
    // 渐变相关
    std::string gradientType;  // "Linear", "Radial", "Path"
    float angle = 0.0f;
    std::string pathType;
    std::unique_ptr<RectJsonData> fillToRect;
    std::unique_ptr<RectJsonData> tileRect;
    std::vector<GradientStopJsonData> gradientStops;
};

} // namespace OfficeHelper

