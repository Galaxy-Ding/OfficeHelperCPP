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
 * 文本框元素
 * 表示 PowerPoint 中的文本框元素
 */
class TextBoxElement : public BaseElement {
public:
    TextBoxElement();
    ~TextBoxElement() override = default;
    
    std::string GetElementType() const override { return "textbox"; }
    
    /**
     * 从 Shape 节点初始化
     * @param shapeNode Shape XML 节点
     * @param zip ZIP 归档
     * @param comInteropReader COM Interop 字体大小读取器（可选）
     * @param slideIndex 幻灯片索引（0-based）
     */
    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;

protected:
    /**
     * 初始化组件
     * @param shapeNode Shape XML 节点
     * @param zip ZIP 归档
     * @param comInteropReader COM Interop 字体大小读取器
     * @param slideIndex 幻灯片索引
     */
    void InitializeComponents(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader,
        int slideIndex
    );
};

} // namespace OfficeHelper

