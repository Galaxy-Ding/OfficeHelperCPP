#include "elements/group_element.hpp"

#include "components/line_coordinates_component.hpp"
#include "components/position_component.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"

#include <pugixml.hpp>

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <iomanip>
#include <sstream>

namespace OfficeHelper {

namespace {

constexpr double kEpsilon = 1e-6;

std::string EscapeJson(const std::string& s) {
    std::string result;
    result.reserve(s.size() * 2);
    for (char c : s) {
        switch (c) {
            case '\\': result += "\\\\"; break;
            case '"': result += "\\\""; break;
            case '\n': result += "\\n"; break;
            case '\r': result += "\\r"; break;
            case '\t': result += "\\t"; break;
            default: result += c; break;
        }
    }
    return result;
}

bool ParseBooleanAttribute(const pugi::xml_node& node, const char* name) {
    const pugi::xml_attribute attr = node.attribute(name);
    if (!attr) {
        return false;
    }

    const std::string value = attr.as_string("");
    return value == "1" || value == "true" || value == "TRUE" || value == "True";
}

std::pair<double, double> RotatePoint(
    double x,
    double y,
    double centerX,
    double centerY,
    double rotationDegrees
) {
    if (std::abs(rotationDegrees) < kEpsilon) {
        return {x, y};
    }

    const double radians = rotationDegrees * 3.14159265358979323846 / 180.0;
    const double cosV = std::cos(radians);
    const double sinV = std::sin(radians);

    const double dx = x - centerX;
    const double dy = y - centerY;

    const double rx = centerX + dx * cosV - dy * sinV;
    const double ry = centerY + dx * sinV + dy * cosV;
    return {rx, ry};
}

} // namespace

GroupElement::GroupElement() {
    id = "";
    name = "";
    specialType = "";
    bounds_ = ShapeBounds();
}

void GroupElement::InitializeFromGroupShape(
    const pugi::xml_node& groupNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    (void)zip;
    (void)comInteropReader;
    (void)slideIndex;

    try {
        pugi::xml_node nvGrpSpPr = groupNode.child("p:nvGrpSpPr");
        if (nvGrpSpPr) {
            pugi::xml_node cNvPr = nvGrpSpPr.child("p:cNvPr");
            if (cNvPr) {
                name = cNvPr.attribute("name").as_string("");
                id = cNvPr.attribute("id").as_string("");
            }
        }

        pugi::xml_node grpSpPr = groupNode.child("p:grpSpPr");
        if (!grpSpPr) {
            return;
        }

        pugi::xml_node xfrm = grpSpPr.child("a:xfrm");
        if (!xfrm) {
            return;
        }

        pugi::xml_node off = xfrm.child("a:off");
        pugi::xml_node ext = xfrm.child("a:ext");

        const int64_t x = off.attribute("x").as_llong(0);
        const int64_t y = off.attribute("y").as_llong(0);
        const int64_t cx = ext.attribute("cx").as_llong(0);
        const int64_t cy = ext.attribute("cy").as_llong(0);
        const double rotation = static_cast<double>(xfrm.attribute("rot").as_llong(0)) / 60000.0;

        bounds_.x = UnitConverter::EmuToCm(x);
        bounds_.y = UnitConverter::EmuToCm(y);
        bounds_.width = UnitConverter::EmuToCm(cx);
        bounds_.height = UnitConverter::EmuToCm(cy);
        bounds_.rotation = rotation;

        pugi::xml_node chOff = xfrm.child("a:chOff");
        pugi::xml_node chExt = xfrm.child("a:chExt");

        childOffsetX_ = UnitConverter::EmuToCm(chOff.attribute("x").as_llong(0));
        childOffsetY_ = UnitConverter::EmuToCm(chOff.attribute("y").as_llong(0));
        childWidth_ = UnitConverter::EmuToCm(chExt.attribute("cx").as_llong(0));
        childHeight_ = UnitConverter::EmuToCm(chExt.attribute("cy").as_llong(0));

        if (childWidth_ <= kEpsilon) {
            childWidth_ = std::max(bounds_.width, kEpsilon);
        }
        if (childHeight_ <= kEpsilon) {
            childHeight_ = std::max(bounds_.height, kEpsilon);
        }

        flipHorizontal_ = ParseBooleanAttribute(xfrm, "flipH");
        flipVertical_ = ParseBooleanAttribute(xfrm, "flipV");
        hasChildTransform_ = true;
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Elements,
            "GroupElement",
            "InitializeFromGroupShape",
            "鍒濆鍖栫粍鍚堝厓绱犳椂鍑洪敊: " + std::string(ex.what())
        );
        bounds_ = ShapeBounds();
        hasChildTransform_ = false;
    }
}

void GroupElement::InitializeFromShape(
    const pugi::xml_node& shapeNode,
    ZipArchive& zip,
    ComInteropFontSizeReader* comInteropReader,
    int slideIndex
) {
    InitializeFromGroupShape(shapeNode, zip, comInteropReader, slideIndex);
}

std::pair<double, double> GroupElement::TransformPoint(double x, double y) const {
    if (!hasChildTransform_) {
        return {x, y};
    }

    const double scaleX = bounds_.width / childWidth_;
    const double scaleY = bounds_.height / childHeight_;

    double mappedX = bounds_.x + (x - childOffsetX_) * scaleX;
    double mappedY = bounds_.y + (y - childOffsetY_) * scaleY;

    const double centerX = bounds_.x + bounds_.width / 2.0;
    const double centerY = bounds_.y + bounds_.height / 2.0;

    if (flipHorizontal_) {
        mappedX = 2.0 * centerX - mappedX;
    }
    if (flipVertical_) {
        mappedY = 2.0 * centerY - mappedY;
    }

    return RotatePoint(mappedX, mappedY, centerX, centerY, bounds_.rotation);
}

void GroupElement::TransformBounds(ShapeBounds& bounds) const {
    if (!hasChildTransform_ || (!bounds.IsValid() &&
        std::abs(bounds.width) <= kEpsilon && std::abs(bounds.height) <= kEpsilon)) {
        return;
    }

    const std::pair<double, double> p1 = TransformPoint(bounds.x, bounds.y);
    const std::pair<double, double> p2 = TransformPoint(bounds.x + bounds.width, bounds.y);
    const std::pair<double, double> p3 = TransformPoint(bounds.x + bounds.width, bounds.y + bounds.height);
    const std::pair<double, double> p4 = TransformPoint(bounds.x, bounds.y + bounds.height);

    const double minX = std::min({p1.first, p2.first, p3.first, p4.first});
    const double minY = std::min({p1.second, p2.second, p3.second, p4.second});
    const double maxX = std::max({p1.first, p2.first, p3.first, p4.first});
    const double maxY = std::max({p1.second, p2.second, p3.second, p4.second});

    bounds.x = minX;
    bounds.y = minY;
    bounds.width = maxX - minX;
    bounds.height = maxY - minY;
    bounds.rotation += bounds_.rotation;
}

void GroupElement::ApplyGroupTransformRecursively(const std::shared_ptr<BaseElement>& element) {
    if (!element || !hasChildTransform_) {
        return;
    }

    auto position = element->GetComponent<PositionComponent>();
    if (position) {
        TransformBounds(position->bounds);
    }

    auto lineCoordinates = element->GetComponent<LineCoordinatesComponent>();
    if (lineCoordinates && lineCoordinates->HasValidCoordinates()) {
        const auto transformedStart = TransformPoint(lineCoordinates->startX, lineCoordinates->startY);
        const auto transformedEnd = TransformPoint(lineCoordinates->endX, lineCoordinates->endY);
        lineCoordinates->startX = transformedStart.first;
        lineCoordinates->startY = transformedStart.second;
        lineCoordinates->endX = transformedEnd.first;
        lineCoordinates->endY = transformedEnd.second;
    }

    auto group = std::dynamic_pointer_cast<GroupElement>(element);
    if (group) {
        TransformBounds(group->bounds_);
        for (const auto& child : group->children_) {
            ApplyGroupTransformRecursively(child);
        }
    }
}

void GroupElement::ApplyGroupTransformToChildren() {
    if (!hasChildTransform_) {
        return;
    }

    for (const auto& child : children_) {
        ApplyGroupTransformRecursively(child);
    }
}

void GroupElement::SetChildren(std::vector<std::shared_ptr<BaseElement>> children) {
    children_ = std::move(children);
    ApplyGroupTransformToChildren();
}

std::string GroupElement::ToJson() const {
    std::ostringstream oss;
    oss << "{";
    oss << "\"type\":\"group\"";
    oss << ",\"name\":\"" << EscapeJson(name) << "\"";
    if (!id.empty()) {
        oss << ",\"id\":\"" << EscapeJson(id) << "\"";
    }

    char boxBuffer[128];
    snprintf(
        boxBuffer,
        sizeof(boxBuffer),
        "%.2f,%.2f,%.2f,%.2f",
        bounds_.x,
        bounds_.y,
        bounds_.width,
        bounds_.height
    );
    oss << ",\"box\":\"" << boxBuffer << "\"";
    oss << ",\"rotation\":" << std::fixed << std::setprecision(1) << bounds_.rotation;
    oss << ",\"hastext\":0";
    oss << ",\"children\":[";
    for (size_t i = 0; i < children_.size(); ++i) {
        if (i > 0) {
            oss << ",";
        }
        if (children_[i]) {
            oss << children_[i]->ToJson();
        } else {
            oss << "{}";
        }
    }
    oss << "]";
    oss << "}";
    return oss.str();
}

} // namespace OfficeHelper
