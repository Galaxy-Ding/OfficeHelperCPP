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
 * 图片元素
 * 表示 PowerPoint 中的图片元素
 */
class PictureElement : public BaseElement {
public:
    PictureElement();
    ~PictureElement() override = default;
    
    std::string GetElementType() const override { return "picture"; }
    
    /**
     * 从 Picture 节点初始化
     */
    void InitializeFromPicture(
        const pugi::xml_node& pictureNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1,
        bool includePictureData = true,
        const std::string& sourcePartPath = ""
    );
    
    /**
     * 从 Shape 节点初始化（兼容接口）
     */
    void InitializeFromShape(
        const pugi::xml_node& shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    ) override;
};

} // namespace OfficeHelper

