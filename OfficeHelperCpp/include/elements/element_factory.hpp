#pragma once

#include <memory>
#include <string>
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
 * 元素工厂
 * 根据 XML 节点类型创建相应的元素对象
 */
class ElementFactory {
public:
    ElementFactory() = delete; // 静态类
    
    /**
     * 从 Shape 节点创建元素
     * @param shapeNode Shape XML 节点
     * @param zip ZIP 归档（用于读取相关资源）
     * @param comInteropReader COM Interop 字体大小读取器（可选）
     * @param slideIndex 幻灯片索引（0-based）
     * @return 元素对象，失败返回 nullptr
     */
    static std::shared_ptr<BaseElement> CreateFromShape(
        pugi::xml_node shapeNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    );
    
    /**
     * 从 GraphicFrame 节点创建元素（表格）
     * @param graphicFrameNode GraphicFrame XML 节点
     * @param zip ZIP 归档
     * @param comInteropReader COM Interop 字体大小读取器（可选）
     * @param slideIndex 幻灯片索引（0-based）
     * @return 元素对象，失败返回 nullptr
     */
    static std::shared_ptr<BaseElement> CreateFromGraphicFrame(
        pugi::xml_node graphicFrameNode,
        ZipArchive& zip,
        ComInteropFontSizeReader* comInteropReader = nullptr,
        int slideIndex = -1
    );

private:
    /**
     * 判断形状类型
     * @param shapeNode Shape XML 节点
     * @return 形状类型字符串："textbox" / "line" / "autoshape"
     */
    static std::string DetermineShapeType(pugi::xml_node shapeNode);
    
    /**
     * 检查是否有文本
     * @param shapeNode Shape XML 节点
     * @return 是否有文本
     */
    static bool HasText(pugi::xml_node shapeNode);
    
    /**
     * 检查是否是占位符
     * @param shapeNode Shape XML 节点
     * @return 是否是占位符
     */
    static bool IsPlaceholder(pugi::xml_node shapeNode);
};

} // namespace OfficeHelper

