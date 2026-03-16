#pragma once

#include <string>

namespace OfficeHelper {

struct ParagraphStyleJsonData {
    std::string fontName;
    float fontSize = 0.0f;
    std::string fontColor;
    int bold = 0;
    int italic = 0;
    int underline = 0;
    int strikethrough = 0;
};

} // namespace OfficeHelper

