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
 * 表格元素
 * 表示 PowerPoint 中的表格元素
 */
class TableElement : public BaseElement {
public:
    TableElement();
    ~TableElement() override = default;
    
    std::string GetElementType() const override { return "table"; }
    
    /**
     * 从 GraphicFrame 节点初始化
     */
    void InitializeFromGraphicFrame(
        pugi::xml_node graphicFrameNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    );
    
    /**
     * 从 Shape 节点初始化（兼容接口，表格不使用）
     */
    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;

    std::string ToJson() const override;
};

} // namespace OfficeHelper

