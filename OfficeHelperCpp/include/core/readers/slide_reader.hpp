#pragma once

#include <vector>
#include <memory>
#include <string>
#include "elements/base_element.hpp"
#include "utils/logger.hpp"

// 前向声明
namespace pugi {
    class xml_node;
    class xml_document;
}

namespace OfficeHelper {
    class ZipArchive;
    class ComInteropFontSizeReader;
}

namespace OfficeHelper {

/**
 * 幻灯片读取器
 * 负责读取单个幻灯片的内容
 */
class SlideReader {
public:
    SlideReader();
    ~SlideReader() = default;
    
    /**
     * 设置 COM Interop 字体大小读取器
     */
    void SetComInteropFontSizeReader(ComInteropFontSizeReader* reader);
    
    /**
     * 设置演示文稿文件路径
     */
    void SetPresentationFilePath(const std::string& filePath);

    /**
     * 设置当前正在读取的部件路径（如 slides/slide1.xml、slideLayouts/slideLayout1.xml）
     */
    void SetCurrentPartPath(const std::string& partPath);
    
    /**
     * 读取幻灯片（从 XML 文档）
     * @param slideDoc 幻灯片 XML 文档
     * @param slideIndex 幻灯片索引（0-based）
     * @param zip ZIP 归档（用于读取相关资源）
     * @return 元素列表
     */
    std::vector<std::shared_ptr<BaseElement>> ReadSlide(
        pugi::xml_document& slideDoc,
        int slideIndex,
        ZipArchive& zip
    );

private:
    /**
     * 读取 ShapeTree（通用方法）
     */
    std::vector<std::shared_ptr<BaseElement>> ReadShapeTree(
        pugi::xml_node shapeTree,
        ZipArchive& zip,
        int slideIndex,
        int depth = 0
    );
    
    ComInteropFontSizeReader* comInteropFontSizeReader_ = nullptr;
    std::string presentationFilePath_;
    std::string currentPartPath_;
};

} // namespace OfficeHelper

