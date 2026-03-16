#pragma once

#include "interfaces/i_element_component.hpp"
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
 * 阴影组件
 * 处理形状的阴影属性
 */
class ShadowComponent : public IElementComponent {
public:
    ShadowComponent();
    ~ShadowComponent() override = default;
    
    std::string GetComponentType() const override { return "Shadow"; }
    
    /**
     * 从 Shape 节点提取阴影信息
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
    bool hasShadow = false;
    // TODO: 添加阴影详细信息
};

} // namespace OfficeHelper

