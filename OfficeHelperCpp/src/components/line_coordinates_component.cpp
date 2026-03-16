#include "components/line_coordinates_component.hpp"

#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"

#include <pugixml.hpp>

#include <algorithm>
#include <cmath>
#include <cctype>
#include <iomanip>
#include <limits>
#include <sstream>
#include <string>

namespace OfficeHelper {
namespace {

constexpr double kMinLineThicknessCm = 0.01;
constexpr double kEpsilon = 1e-6;

std::string GetLocalName(const char* qualifiedName) {
    if (qualifiedName == nullptr) {
        return "";
    }

    std::string name(qualifiedName);
    const size_t colonPos = name.find(':');
    if (colonPos == std::string::npos) {
        return name;
    }

    return name.substr(colonPos + 1);
}

std::string ToLowerCopy(std::string value) {
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value;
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

bool IsFinite(double value) {
    return std::isfinite(value);
}

bool ParseBooleanAttribute(const pugi::xml_node& node, const char* attributeName) {
    pugi::xml_attribute attribute = node.attribute(attributeName);
    if (!attribute) {
        return false;
    }

    const std::string rawValue = ToLowerCopy(attribute.as_string(""));
    return rawValue == "1" || rawValue == "true" || rawValue == "t";
}

} // namespace

LineCoordinatesComponent::LineCoordinatesComponent() {
    Reset();
}

void LineCoordinatesComponent::Reset() {
    startX = -1.0;
    startY = -1.0;
    endX = -1.0;
    endY = -1.0;
    extractionMethod.clear();
}

bool LineCoordinatesComponent::HasValidCoordinates() const {
    return startX >= 0.0 && startY >= 0.0 && endX >= 0.0 && endY >= 0.0 &&
           IsFinite(startX) && IsFinite(startY) && IsFinite(endX) && IsFinite(endY);
}

ShapeBounds LineCoordinatesComponent::CalculateBoundsFromCoordinates(double rotation) const {
    ShapeBounds bounds;
    if (!HasValidCoordinates()) {
        return bounds;
    }

    const double xMin = std::min(startX, endX);
    const double yMin = std::min(startY, endY);
    const double xMax = std::max(startX, endX);
    const double yMax = std::max(startY, endY);

    bounds.x = xMin;
    bounds.y = yMin;
    bounds.width = xMax - xMin;
    bounds.height = yMax - yMin;
    bounds.rotation = rotation;

    if (bounds.width < kMinLineThicknessCm) {
        const double diff = kMinLineThicknessCm - bounds.width;
        bounds.x -= diff / 2.0;
        bounds.width = kMinLineThicknessCm;
    }

    if (bounds.height < kMinLineThicknessCm) {
        const double diff = kMinLineThicknessCm - bounds.height;
        bounds.y -= diff / 2.0;
        bounds.height = kMinLineThicknessCm;
    }

    return bounds;
}

void LineCoordinatesComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    (void)zip;
    Reset();

    try {
        if (TryExtractConnectorFormat(shapeNode)) {
            return;
        }

        if (TryExtractFromNodes(shapeNode)) {
            return;
        }

        (void)TryExtractFromBounds(shapeNode);
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Components,
            "LineCoordinatesComponent",
            "ExtractFromShape",
            std::string("提取线条坐标失败: ") + ex.what()
        );
        Reset();
    }
}

std::string LineCoordinatesComponent::ToJson() const {
    if (!HasValidCoordinates()) {
        return "null";
    }

    auto round2 = [](double value) {
        return std::floor(value * 100.0 + 0.500001) / 100.0;
    };

    std::ostringstream oss;
    oss << "\"start_x\":" << std::fixed << std::setprecision(2) << round2(startX);
    oss << ",\"start_y\":" << std::fixed << std::setprecision(2) << round2(startY);
    oss << ",\"end_x\":" << std::fixed << std::setprecision(2) << round2(endX);
    oss << ",\"end_y\":" << std::fixed << std::setprecision(2) << round2(endY);
    return oss.str();
}

bool LineCoordinatesComponent::TryExtractConnectorFormat(const pugi::xml_node& shapeNode) {
    if (!IsConnectorShape(shapeNode)) {
        return false;
    }

    ShapeBounds bounds;
    if (!TryReadTransformBounds(shapeNode, bounds)) {
        return false;
    }

    return TryExtractFromBoundsInternal(bounds, "ConnectorFormat", ResolvePresetGeometry(shapeNode));
}

bool LineCoordinatesComponent::TryExtractFromNodes(const pugi::xml_node& shapeNode) {
    pugi::xml_node spPr = shapeNode.child("p:spPr");
    if (!spPr) {
        return false;
    }

    pugi::xml_node custGeom = spPr.child("a:custGeom");
    if (!custGeom) {
        return false;
    }

    pugi::xml_node path = custGeom.child("a:pathLst").child("a:path");
    if (!path) {
        return false;
    }

    ShapeBounds bounds;
    if (!TryReadTransformBounds(shapeNode, bounds)) {
        return false;
    }

    const double pathWidth = path.attribute("w").as_double(0.0);
    const double pathHeight = path.attribute("h").as_double(0.0);
    if (pathWidth <= kEpsilon || pathHeight <= kEpsilon ||
        bounds.width <= kEpsilon || bounds.height <= kEpsilon) {
        return false;
    }

    bool hasStart = false;
    bool hasEnd = false;
    double startPathX = 0.0;
    double startPathY = 0.0;
    double endPathX = 0.0;
    double endPathY = 0.0;

    auto collectPoint = [&](const pugi::xml_node& ptNode) {
        if (!ptNode) {
            return;
        }

        const double px = ptNode.attribute("x").as_double(std::numeric_limits<double>::quiet_NaN());
        const double py = ptNode.attribute("y").as_double(std::numeric_limits<double>::quiet_NaN());
        if (!IsFinite(px) || !IsFinite(py)) {
            return;
        }

        if (!hasStart) {
            startPathX = px;
            startPathY = py;
            hasStart = true;
        }
        endPathX = px;
        endPathY = py;
        hasEnd = true;
    };

    for (pugi::xml_node commandNode : path.children()) {
        collectPoint(commandNode.child("a:pt"));
        for (pugi::xml_node ptNode : commandNode.children("a:pt")) {
            collectPoint(ptNode);
        }
    }

    if (!hasStart || !hasEnd) {
        return false;
    }

    const double startXUnrotated = bounds.x + (startPathX / pathWidth) * bounds.width;
    const double startYUnrotated = bounds.y + (startPathY / pathHeight) * bounds.height;
    const double endXUnrotated = bounds.x + (endPathX / pathWidth) * bounds.width;
    const double endYUnrotated = bounds.y + (endPathY / pathHeight) * bounds.height;

    const double centerX = bounds.x + bounds.width / 2.0;
    const double centerY = bounds.y + bounds.height / 2.0;

    const auto startRotated = RotatePoint(
        startXUnrotated,
        startYUnrotated,
        centerX,
        centerY,
        bounds.rotation
    );
    const auto endRotated = RotatePoint(
        endXUnrotated,
        endYUnrotated,
        centerX,
        centerY,
        bounds.rotation
    );

    startX = startRotated.first;
    startY = startRotated.second;
    endX = endRotated.first;
    endY = endRotated.second;

    if (!HasValidCoordinates()) {
        Reset();
        return false;
    }

    extractionMethod = "Nodes";
    return true;
}

bool LineCoordinatesComponent::TryExtractFromBounds(const pugi::xml_node& shapeNode) {
    ShapeBounds bounds;
    if (!TryReadTransformBounds(shapeNode, bounds)) {
        return false;
    }

    return TryExtractFromBoundsInternal(bounds, "Bounds", ResolvePresetGeometry(shapeNode));
}

bool LineCoordinatesComponent::TryReadTransformBounds(
    const pugi::xml_node& shapeNode,
    ShapeBounds& bounds
) const {
    pugi::xml_node spPr = shapeNode.child("p:spPr");
    if (!spPr) {
        return false;
    }

    pugi::xml_node xfrm = spPr.child("a:xfrm");
    if (!xfrm) {
        xfrm = spPr.child("p:xfrm");
    }
    if (!xfrm) {
        return false;
    }

    pugi::xml_node off = xfrm.child("a:off");
    if (!off) {
        off = xfrm.child("p:off");
    }

    pugi::xml_node ext = xfrm.child("a:ext");
    if (!ext) {
        ext = xfrm.child("p:ext");
    }

    const int64_t x = off.attribute("x").as_llong(0);
    const int64_t y = off.attribute("y").as_llong(0);
    const int64_t cx = ext.attribute("cx").as_llong(0);
    const int64_t cy = ext.attribute("cy").as_llong(0);
    const double rotation = static_cast<double>(xfrm.attribute("rot").as_llong(0)) / 60000.0;

    bounds.x = UnitConverter::EmuToCm(x);
    bounds.y = UnitConverter::EmuToCm(y);
    bounds.width = UnitConverter::EmuToCm(cx);
    bounds.height = UnitConverter::EmuToCm(cy);
    bounds.rotation = rotation;
    bounds.flipHorizontal = ParseBooleanAttribute(xfrm, "flipH");
    bounds.flipVertical = ParseBooleanAttribute(xfrm, "flipV");
    return true;
}

bool LineCoordinatesComponent::TryExtractFromBoundsInternal(
    const ShapeBounds& bounds,
    const std::string& method,
    const std::string& presetGeometry
) {
    if (bounds.width <= kEpsilon && bounds.height <= kEpsilon) {
        return false;
    }

    double sx = 0.0;
    double sy = 0.0;
    double ex = 0.0;
    double ey = 0.0;

    const std::string preset = ToLowerCopy(presetGeometry);

    if (preset == "line" || preset == "straightconnector1") {
        // line / straightConnector1 default path: top-left -> bottom-right
        sx = bounds.x;
        sy = bounds.y;
        ex = bounds.x + bounds.width;
        ey = bounds.y + bounds.height;
    } else if (preset == "lineinv") {
        // lineInv default path: bottom-left -> top-right
        sx = bounds.x;
        sy = bounds.y + bounds.height;
        ex = bounds.x + bounds.width;
        ey = bounds.y;
    } else if (bounds.width >= bounds.height) {
        sx = bounds.x;
        sy = bounds.y + bounds.height / 2.0;
        ex = bounds.x + bounds.width;
        ey = sy;
    } else {
        sx = bounds.x + bounds.width / 2.0;
        sy = bounds.y;
        ex = sx;
        ey = bounds.y + bounds.height;
    }

    if (bounds.flipHorizontal) {
        const double right = bounds.x + bounds.width;
        sx = right - (sx - bounds.x);
        ex = right - (ex - bounds.x);
    }

    if (bounds.flipVertical) {
        const double bottom = bounds.y + bounds.height;
        sy = bottom - (sy - bounds.y);
        ey = bottom - (ey - bounds.y);
    }

    const double centerX = bounds.x + bounds.width / 2.0;
    const double centerY = bounds.y + bounds.height / 2.0;

    const auto startRotated = RotatePoint(sx, sy, centerX, centerY, bounds.rotation);
    const auto endRotated = RotatePoint(ex, ey, centerX, centerY, bounds.rotation);

    startX = startRotated.first;
    startY = startRotated.second;
    endX = endRotated.first;
    endY = endRotated.second;

    if (!HasValidCoordinates()) {
        Reset();
        return false;
    }

    extractionMethod = method;
    return true;
}

std::string LineCoordinatesComponent::ResolvePresetGeometry(const pugi::xml_node& shapeNode) const {
    pugi::xml_node prstGeom = shapeNode.child("p:spPr").child("a:prstGeom");
    if (!prstGeom) {
        return "";
    }

    return prstGeom.attribute("prst").as_string("");
}

bool LineCoordinatesComponent::IsConnectorShape(const pugi::xml_node& shapeNode) const {
    if (GetLocalName(shapeNode.name()) == "cxnSp") {
        return true;
    }

    pugi::xml_node prstGeom = shapeNode.child("p:spPr").child("a:prstGeom");
    if (!prstGeom) {
        return false;
    }

    const std::string preset = ToLowerCopy(prstGeom.attribute("prst").as_string(""));
    return preset.find("connector") != std::string::npos;
}

} // namespace OfficeHelper
