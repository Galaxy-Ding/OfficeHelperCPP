#pragma once

#include "interfaces/i_element_component.hpp"
#include "models/color_info.hpp"
#include <string>

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {
    class ZipArchive;
}

namespace OfficeHelper {

/**
 * 线条组件
 * 处理形状的线条属性
 */
class LineComponent : public IElementComponent {
public:
    LineComponent();
    ~LineComponent() override = default;
    
    std::string GetComponentType() const override { return "Line"; }
    
    /**
     * 从 Shape 节点提取线条信息
     */
    void ExtractFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip
    ) override;
    
    /**
     * 转换为JSON字符串
     */
    std::string ToJson() const override;
    
    // 属性
    bool hasLine = false;
    std::string lineStyle = "solid"; // "solid", "dashed", etc.
    std::string fillType = "none";
    float lineWidth = 0.0f; // 厘米
    ColorInfo lineColor;
    float transparency = 0.0f;
    bool hasEndArrow = false;
    std::string endArrowStyle;
    std::string dashStyle;
};

} // namespace OfficeHelper

