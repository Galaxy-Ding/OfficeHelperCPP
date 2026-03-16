#include "components/position_component.hpp"
#include "utils/unit_converter.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>
#include <cmath>
#include <sstream>
#include <iomanip>
#include <string>

namespace OfficeHelper {

namespace {

bool ParseBooleanAttribute(const pugi::xml_node& node, const char* name) {
    const pugi::xml_attribute attr = node.attribute(name);
    if (!attr) {
        return false;
    }

    const std::string value = attr.as_string("");
    return value == "1" || value == "true" || value == "TRUE" || value == "True";
}

} // namespace

PositionComponent::PositionComponent() {
    bounds = ShapeBounds();
}

void PositionComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    try {
        pugi::xml_node spPr = shapeNode.child("p:spPr");
        if (!spPr) {
            bounds = ShapeBounds();
            return;
        }
        
        pugi::xml_node xfrm = spPr.child("a:xfrm");
        if (!xfrm) {
            xfrm = spPr.child("p:xfrm");
        }
        if (!xfrm) {
            bounds = ShapeBounds();
            return;
        }
        
        // 提取偏移量
        pugi::xml_node off = xfrm.child("a:off");
        if (!off) {
            off = xfrm.child("p:off");
        }
        int64_t x = 0, y = 0;
        if (off) {
            x = off.attribute("x").as_llong(0);
            y = off.attribute("y").as_llong(0);
        }
        
        // 提取尺寸
        pugi::xml_node ext = xfrm.child("a:ext");
        if (!ext) {
            ext = xfrm.child("p:ext");
        }
        int64_t cx = 0, cy = 0;
        if (ext) {
            cx = ext.attribute("cx").as_llong(0);
            cy = ext.attribute("cy").as_llong(0);
        }
        
        // 提取旋转角度（单位：60000分之一度，存储在 xfrm@rot）
        double rotation = static_cast<double>(xfrm.attribute("rot").as_llong(0)) / 60000.0;
        
        // 转换为厘米
        bounds.x = UnitConverter::EmuToCm(x);
        bounds.y = UnitConverter::EmuToCm(y);
        bounds.width = UnitConverter::EmuToCm(cx);
        bounds.height = UnitConverter::EmuToCm(cy);
        bounds.rotation = rotation;
        bounds.flipHorizontal = ParseBooleanAttribute(xfrm, "flipH");
        bounds.flipVertical = ParseBooleanAttribute(xfrm, "flipV");
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "PositionComponent", "ExtractFromShape",
            "提取位置信息时出错: " + std::string(ex.what()));
        bounds = ShapeBounds();
    }
}

std::string PositionComponent::ToJson() const {
    if (!IsEnabled()) {
        return "null";
    }

    auto round2 = [](double value) {
        return std::floor(value * 100.0 + 0.500001) / 100.0;
    };
    auto round1 = [](double value) {
        return std::floor(value * 10.0 + 0.500001) / 10.0;
    };

    std::ostringstream oss;
    oss << "\"box\":\""
        << std::fixed << std::setprecision(2)
        << round2(bounds.x) << ","
        << round2(bounds.y) << ","
        << round2(bounds.width) << ","
        << round2(bounds.height)
        << "\",\"rotation\":"
        << std::fixed << std::setprecision(1)
        << round1(bounds.rotation)
        << ",\"flip_h\":" << (bounds.flipHorizontal ? 1 : 0)
        << ",\"flip_v\":" << (bounds.flipVertical ? 1 : 0);
    return oss.str();
}

} // namespace OfficeHelper

