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
 * 图片组件
 * 处理图片相关的所有属性
 */
class PictureComponent : public IElementComponent {
public:
    PictureComponent();
    ~PictureComponent() override = default;
    
    std::string GetComponentType() const override { return "Picture"; }
    
    /**
     * 从 Picture 节点提取图片信息
     * @param pictureNode Picture XML 节点
     * @param zip ZIP 归档
     * @param slidePath 幻灯片路径（如 "slides/slide1.xml"），用于查找关系文件
     */
    void ExtractFromPicture(
        pugi::xml_node pictureNode,
        ZipArchive& zip,
        const std::string& slidePath = ""
    );
    
    /**
     * 从 Shape 节点提取（占位符，图片元素不使用此方法）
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
    bool hasPicture = false;
    std::string imageBase64;
    std::string imageFormat; // "png", "jpg", "gif", "bmp", etc.
    std::string imagePath;
    int originalWidth = 0;
    int originalHeight = 0;
};

} // namespace OfficeHelper

