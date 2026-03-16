#include "core/title/title_detector.hpp"

#include "components/position_component.hpp"
#include "components/text_component.hpp"
#include "core/title/title_config_manager.hpp"
#include "elements/base_element.hpp"

#include <cmath>

namespace OfficeHelper {

namespace {

bool CheckAndApplyTitleLevel(
    const std::shared_ptr<BaseElement>& element,
    const TitleLevelConfig& levelConfig,
    int level
) {
    if (!element) {
        return false;
    }

    auto textComponent = element->GetComponent<TextComponent>();
    if (!textComponent || !textComponent->hasText || textComponent->textContent.empty()) {
        return false;
    }

    auto positionComponent = element->GetComponent<PositionComponent>();
    if (!positionComponent) {
        return false;
    }

    bool positionMatch = false;
    bool fontSizeMatch = false;
    float iouScore = 0.0f;

    if (levelConfig.enablePositionDetection) {
        std::array<float, 4> bounds = {
            static_cast<float>(positionComponent->bounds.x),
            static_cast<float>(positionComponent->bounds.y),
            static_cast<float>(positionComponent->bounds.width),
            static_cast<float>(positionComponent->bounds.height)
        };
        iouScore = TitleDetector::CalculateIou(bounds, levelConfig.boundingBox);
        positionMatch = iouScore >= levelConfig.iouThreshold;
    }

    if (levelConfig.enableFontSizeDetection) {
        const float fontSize = textComponent->fontSize;
        fontSizeMatch = std::fabs(fontSize - levelConfig.fontSize) <= levelConfig.fontSizeTolerance;
    }

    bool isTitle = false;
    std::string method = "none";
    float confidence = 0.0f;
    if (levelConfig.enablePositionDetection && levelConfig.enableFontSizeDetection) {
        if (positionMatch || fontSizeMatch) {
            isTitle = true;
            if (positionMatch && fontSizeMatch) {
                method = "both";
                confidence = 1.0f;
            } else if (positionMatch) {
                method = "position";
                confidence = iouScore;
            } else {
                method = "font_size";
                confidence = 0.8f;
            }
        }
    } else if (levelConfig.enablePositionDetection) {
        if (positionMatch) {
            isTitle = true;
            method = "position";
            confidence = iouScore;
        }
    } else if (levelConfig.enableFontSizeDetection) {
        if (fontSizeMatch) {
            isTitle = true;
            method = "font_size";
            confidence = 0.8f;
        }
    }

    if (!isTitle) {
        return false;
    }

    element->titleDetection.level = level;
    element->titleDetection.method = method;
    element->titleDetection.confidence = confidence;
    element->titleDetection.iouScore = iouScore;
    element->titleDetection.fontSize = textComponent->fontSize;
    return true;
}

} // namespace

bool TitleDetector::DetectTitle(
    const std::shared_ptr<BaseElement>& element,
    const TitleDetectionConfig* config
) {
    if (!element) {
        return false;
    }

    element->titleDetection = TitleDetectionInfo();

    const TitleDetectionConfig& activeConfig = config != nullptr
        ? *config
        : TitleConfigManager::Instance().CurrentConfig();

    if (activeConfig.title.IsValid() && CheckAndApplyTitleLevel(element, activeConfig.title, 1)) {
        return true;
    }
    if (activeConfig.secondTitle.IsValid() &&
        CheckAndApplyTitleLevel(element, activeConfig.secondTitle, 2)) {
        return true;
    }

    return false;
}

float TitleDetector::CalculateIou(
    const std::array<float, 4>& a,
    const std::array<float, 4>& b
) {
    const float aX1 = a[0];
    const float aY1 = a[1];
    const float aX2 = a[0] + a[2];
    const float aY2 = a[1] + a[3];

    const float bX1 = b[0];
    const float bY1 = b[1];
    const float bX2 = b[0] + b[2];
    const float bY2 = b[1] + b[3];

    const float iX1 = std::max(aX1, bX1);
    const float iY1 = std::max(aY1, bY1);
    const float iX2 = std::min(aX2, bX2);
    const float iY2 = std::min(aY2, bY2);
    if (iX1 >= iX2 || iY1 >= iY2) {
        return 0.0f;
    }

    const float intersection = (iX2 - iX1) * (iY2 - iY1);
    const float areaA = a[2] * a[3];
    const float areaB = b[2] * b[3];
    const float unionArea = areaA + areaB - intersection;
    if (unionArea <= 0.0f) {
        return 0.0f;
    }
    return intersection / unionArea;
}

} // namespace OfficeHelper

