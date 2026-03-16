#pragma once

#include <string>
#include <memory>
#include "models/info/presentation_info.hpp"
#include "utils/logger.hpp"

// 前向声明
namespace OfficeHelper {
    class SlideReader;
    class StyleReader;
    class ZipArchive;
}

// pugixml 前向声明
namespace pugi {
    class xml_document;
    class xml_node;
}

namespace OfficeHelper {

/**
 * 演示文稿读取器
 * 负责读取整个 PowerPoint 文件
 */
class PresentationReader {
public:
    PresentationReader();
    ~PresentationReader();
    
    // 禁止拷贝
    PresentationReader(const PresentationReader&) = delete;
    PresentationReader& operator=(const PresentationReader&) = delete;
    
    /**
     * 读取演示文稿
     * @param filePath 文件路径
     * @return PresentationInfo 对象，失败时 error 字段不为空
     */
    std::unique_ptr<PresentationInfo> ReadPresentation(const std::string& filePath);
    
    /**
     * 是否启用 COM Interop 字体大小回退（默认：true）
     */
    bool enableComInteropFontSizeFallback = true;

private:
    /**
     * 读取演示文稿尺寸
     */
    void ReadSlideSize(pugi::xml_node presentationDoc, PresentationInfo& info);
    
    /**
     * 读取母版幻灯片
     */
    void ReadMasterSlides(ZipArchive& zip, pugi::xml_node presentationDoc, PresentationInfo& info);
    
    /**
     * 读取所有内容幻灯片
     */
    void ReadContentSlides(ZipArchive& zip, pugi::xml_node presentationDoc, PresentationInfo& info);
    
    /**
     * 解析关系文件
     */
    std::string ParseRelationship(ZipArchive& zip, const std::string& sourceFile, const std::string& relationshipId);
    
    std::unique_ptr<SlideReader> slideReader_;
    std::unique_ptr<StyleReader> styleReader_;
};

} // namespace OfficeHelper

