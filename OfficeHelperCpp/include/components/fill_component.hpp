#pragma once

#include "interfaces/i_element_component.hpp"
#include "models/color_info.hpp"
#include <string>
#include <vector>

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {

struct GradientStopInfo {
    double position = 0.0; // 0.0 ~ 1.0
    ColorInfo color;
};
    class ZipArchive;
}

namespace OfficeHelper {

/**
 * 填充组件
 * 处理形状的填充属性
 */
class FillComponent : public IElementComponent {
public:
    FillComponent();
    ~FillComponent() override = default;
    
    std::string GetComponentType() const override { return "Fill"; }
    
    /**
     * 从 Shape 节点提取填充信息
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
    std::string type = "none"; // "solid", "gradient", "picture", "none"
    ColorInfo solidColor;
    float transparency = 0.0f;

    // 渐变填充
    std::string gradientType; // "Linear" / "Path"
    double angle = 0.0;
    std::string pathType;
    bool hasFillToRect = false;
    int fillToRectL = 0;
    int fillToRectT = 0;
    int fillToRectR = 0;
    int fillToRectB = 0;
    std::vector<GradientStopInfo> gradientStops;
};

} // namespace OfficeHelper

