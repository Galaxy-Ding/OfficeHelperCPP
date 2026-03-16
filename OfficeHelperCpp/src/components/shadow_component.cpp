#include "components/shadow_component.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>
#include <sstream>

namespace OfficeHelper {

ShadowComponent::ShadowComponent() {
    hasShadow = false;
}

void ShadowComponent::ExtractFromShape(
    pugi::xml_node shapeNode,
    ZipArchive& zip
) {
    try {
        pugi::xml_node spPr = shapeNode.child("p:spPr");
        if (!spPr) {
            hasShadow = false;
            return;
        }
        
        pugi::xml_node effectLst = spPr.child("a:effectLst");
        if (!effectLst) {
            hasShadow = false;
            return;
        }
        
        // 检查是否有阴影效果
        pugi::xml_node outerShdw = effectLst.child("a:outerShdw");
        pugi::xml_node innerShdw = effectLst.child("a:innerShdw");
        
        hasShadow = (outerShdw || innerShdw);
        
        // TODO: 解析阴影详细信息
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Components, "ShadowComponent", "ExtractFromShape",
            "提取阴影信息时出错: " + std::string(ex.what()));
        hasShadow = false;
    }
}

std::string ShadowComponent::ToJson() const {
    if (!IsEnabled()) {
        return "null";
    }
    
    std::ostringstream oss;
    oss << "\"has_shadow\":" << (hasShadow ? 1 : 0);
    oss << ",\"color\":\"RGB(0, 0, 0)\"";
    oss << ",\"opacity\":0.0";
    oss << ",\"blur\":0.0";
    oss << ",\"distance\":0.0";
    oss << ",\"angle\":0.0";
    oss << ",\"offset_x\":0.0";
    oss << ",\"offset_y\":0.0";
    oss << ",\"size\":0.0";
    oss << ",\"transparency\":0.0";
    oss << ",\"type\":0";
    oss << ",\"style\":0";
    oss << ",\"shadow_type\":\"\"";
    
    return oss.str();
}

} // namespace OfficeHelper

