#pragma once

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
 * 元素组件接口
 * 所有组件都实现此接口
 */
class IElementComponent {
public:
    virtual ~IElementComponent() = default;
    
    /**
     * 获取组件类型
     */
    virtual std::string GetComponentType() const = 0;
    
    /**
     * 是否启用
     */
    virtual bool IsEnabled() const { return enabled_; }
    virtual void SetEnabled(bool enabled) { enabled_ = enabled; }
    
    /**
     * 从 Shape 节点提取组件信息
     * @param shapeNode Shape XML 节点
     * @param zip ZIP 归档（用于读取相关资源）
     */
    virtual void ExtractFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip
    ) = 0;
    
    /**
     * 转换为JSON字符串
     * @return JSON字符串，如果组件未启用或无效则返回"null"
     */
    virtual std::string ToJson() const = 0;

protected:
    bool enabled_ = true;
};

} // namespace OfficeHelper

