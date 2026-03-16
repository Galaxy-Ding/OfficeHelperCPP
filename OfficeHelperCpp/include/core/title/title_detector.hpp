#pragma once

#include "core/title/title_detection_config.hpp"

#include <memory>

namespace OfficeHelper {

class BaseElement;

class TitleDetector {
public:
    static bool DetectTitle(
        const std::shared_ptr<BaseElement>& element,
        const TitleDetectionConfig* config = nullptr
    );
    static float CalculateIou(
        const std::array<float, 4>& a,
        const std::array<float, 4>& b
    );
};

} // namespace OfficeHelper
