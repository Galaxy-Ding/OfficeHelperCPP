#pragma once

#include "interfaces/i_element_component.hpp"
#include "models/shape_bounds.hpp"

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {
    class ZipArchive;
}

namespace OfficeHelper {

/**
 * 位置组件
 * 处理形状的位置和大小
 */
class PositionComponent : public IElementComponent {
public:
    PositionComponent();
    ~PositionComponent() override = default;
    
    std::string GetComponentType() const override { return "Position"; }
    
    /**
     * 从 Shape 节点提取位置信息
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
    ShapeBounds bounds;
};

} // namespace OfficeHelper

