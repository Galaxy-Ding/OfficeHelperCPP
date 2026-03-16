#pragma once

#include "elements/base_element.hpp"
#include "models/shape_bounds.hpp"

#include <memory>
#include <utility>
#include <vector>

// Forward declarations
namespace pugi {
class xml_node;
}

namespace OfficeHelper {
class ZipArchive;
class ComInteropFontSizeReader;
}

namespace OfficeHelper {

class GroupElement : public BaseElement {
public:
    GroupElement();
    ~GroupElement() override = default;

    std::string GetElementType() const override { return "group"; }

    void InitializeFromGroupShape(
        const pugi::xml_node& groupNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    );

    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;

    void SetChildren(std::vector<std::shared_ptr<BaseElement>> children);
    const std::vector<std::shared_ptr<BaseElement>>& GetChildren() const { return children_; }

    std::string ToJson() const override;

private:
    std::pair<double, double> TransformPoint(double x, double y) const;
    void TransformBounds(ShapeBounds& bounds) const;
    void ApplyGroupTransformToChildren();
    void ApplyGroupTransformRecursively(const std::shared_ptr<BaseElement>& element);

    ShapeBounds bounds_;
    double childOffsetX_ = 0.0;
    double childOffsetY_ = 0.0;
    double childWidth_ = 0.0;
    double childHeight_ = 0.0;
    bool hasChildTransform_ = false;
    bool flipHorizontal_ = false;
    bool flipVertical_ = false;
    std::vector<std::shared_ptr<BaseElement>> children_;
};

} // namespace OfficeHelper
