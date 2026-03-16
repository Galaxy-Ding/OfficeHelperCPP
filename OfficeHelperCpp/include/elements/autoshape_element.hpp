#pragma once

#include "elements/base_element.hpp"

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
}

namespace OfficeHelper {

/**
 * 自动形状元素
 * 表示 PowerPoint 中的自动形状元素（矩形、圆形、箭头等）
 */
class AutoShapeElement : public BaseElement {
public:
    AutoShapeElement();
    ~AutoShapeElement() override = default;
    
    std::string GetElementType() const override;
    
    /**
     * 从 Shape 节点初始化
     */
    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;
    
    // 形状类型属性
    std::string shapeType; // 形状类型名称（如 "Rectangle", "Ellipse"）
    int shapeTypeCode; // 形状类型代码

protected:
    /**
     * 初始化组件
     */
    void InitializeComponents(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader,
        int slideIndex,
        bool includeTextComponents
    );
    
    /**
     * 提取形状类型
     */
    void ExtractShapeType(const pugi::xml_node& shapeNode);
    
    /**
     * 获取形状类型名称
     */
    std::string GetShapeTypeName(const std::string& prst);

private:
    std::string elementType_;
};

} // namespace OfficeHelper

