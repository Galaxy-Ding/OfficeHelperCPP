#pragma once

#include <string>

namespace OfficeHelper {

struct TitleDetectionInfo {
    int level = 0;
    float confidence = 0.0f;
    float iouScore = 0.0f;
    float fontSize = 0.0f;
    std::string method = "none";

    bool IsTitle() const {
        return level > 0;
    }
};

} // namespace OfficeHelper

