#pragma once

#include "elements/base_element.hpp"

#include <string>

// Forward declarations
namespace pugi {
class xml_node;
}

namespace OfficeHelper {
class ZipArchive;
class ComInteropFontSizeReader;
}

namespace OfficeHelper {

/**
 * 线条元素（包含普通 line 与 connection shape）
 */
class LineElement : public BaseElement {
public:
    LineElement();
    ~LineElement() override = default;

    std::string GetElementType() const override { return "line"; }

    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;

    std::string ToJson() const override;

private:
    void ExtractBasicProperties(const pugi::xml_node& shapeNode);
    void ExtractSpecialType(const pugi::xml_node& shapeNode);
    void ExtractConnectionBinding(const pugi::xml_node& shapeNode);
    void ApplyCoordinateBasedBoundsOverride();

    std::string startShapeId_;
    int startIndex_ = 0;
    std::string endShapeId_;
    int endIndex_ = 0;
};

} // namespace OfficeHelper

