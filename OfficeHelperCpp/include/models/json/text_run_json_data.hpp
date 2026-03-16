#pragma once

#include <string>
#include "models/json/color_transform_json_data.hpp"
#include "models/json/text_effects_json_data.hpp"

namespace OfficeHelper {

struct TextRunJsonData {
    std::string content;
    std::string font;
    float fontSize = 0.0f;
    std::string fontColor;
    std::string originalHex;
    std::string schemeColor;
    std::unique_ptr<ColorTransformJsonData> colorTransforms;
    
    int fontBold = 0;
    int fontItalic = 0;
    int fontUnderline = 0;
    int fontStrikethrough = 0;
    
    std::unique_ptr<TextEffectsJsonData> textEffects;
};

} // namespace OfficeHelper

