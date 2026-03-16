#pragma once

#include <array>
#include <string>

namespace OfficeHelper {

struct TitleLevelConfig {
    std::array<float, 4> boundingBox {0.0f, 0.0f, 0.0f, 0.0f};
    float fontSize = 0.0f;
    float iouThreshold = 0.3f;
    float fontSizeTolerance = 1.0f;
    bool enablePositionDetection = true;
    bool enableFontSizeDetection = true;

    bool IsValid() const {
        if (!enablePositionDetection && !enableFontSizeDetection) {
            return false;
        }
        if (enablePositionDetection && (boundingBox[2] <= 0.0f || boundingBox[3] <= 0.0f)) {
            return false;
        }
        if (enableFontSizeDetection && fontSize <= 0.0f) {
            return false;
        }
        return true;
    }
};

struct TitleDetectionConfig {
    std::string version = "default";
    TitleLevelConfig title;
    TitleLevelConfig secondTitle;
    bool readPictureData = false;
};

} // namespace OfficeHelper

