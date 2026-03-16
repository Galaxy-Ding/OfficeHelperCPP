#pragma once

#include <string>
#include <memory>
#include <vector>
#include <unordered_map>
#include "models/json/presentation_json_data.hpp"
#include "pugixml.hpp"

// 前向声明
namespace OfficeHelper {
    class ZipArchive;
    class ZipArchiveWriter;
    class OpenXmlSlideWriter;
}

namespace OfficeHelper {

/**
 * OpenXML PowerPoint 写入器
 * 负责完整的 PowerPoint 文件操作，集成所有写入器
 * 从模板创建新文件，写入幻灯片和形状
 */
class OpenXmlPowerPointWriter {
public:
    /**
     * 构造函数
     */
    OpenXmlPowerPointWriter();
    
    /**
     * 析构函数
     */
    ~OpenXmlPowerPointWriter();
    
    // 禁止拷贝
    OpenXmlPowerPointWriter(const OpenXmlPowerPointWriter&) = delete;
    OpenXmlPowerPointWriter& operator=(const OpenXmlPowerPointWriter&) = delete;
    
    // 允许移动
    OpenXmlPowerPointWriter(OpenXmlPowerPointWriter&&) noexcept;
    OpenXmlPowerPointWriter& operator=(OpenXmlPowerPointWriter&&) noexcept;
    
    /**
     * 从模板文件打开演示文稿
     * @param templatePath 模板文件路径
     * @return 是否成功
     */
    bool OpenFromTemplate(const std::string& templatePath);
    
    /**
     * 从 PresentationJsonData 对象写入内容
     * @param jsonData 数据对象
     * @return 是否成功
     */
    bool WriteFromJsonData(const PresentationJsonData& jsonData);
    
    /**
     * 保存到文件
     * @param outputPath 输出文件路径
     * @return 是否成功
     */
    bool SaveAs(const std::string& outputPath);
    
    /**
     * 关闭文档
     */
    void Close();
    
    /**
     * 检查是否已打开
     * @return 是否已打开
     */
    bool IsOpen() const { return isOpen_; }
    
    /**
     * 清除所有内容幻灯片的内容
     * @return 是否成功
     */
    bool ClearAllContentSlides();

private:
    /**
     * 从模板复制所有必要的文件到新 ZIP
     * @return 是否成功
     */
    bool CopyTemplateFiles();
    
    /**
     * 读取 presentation.xml
     * @return presentation.xml 文档，失败返回 nullptr
     */
    std::unique_ptr<pugi::xml_document> ReadPresentationXml();
    
    /**
     * 写入更新后的 presentation.xml
     * @param doc presentation.xml 文档
     * @return 是否成功
     */
    bool WritePresentationXml(pugi::xml_document& doc);
    
    /**
     * 清理资源
     */
    void Cleanup();
    
    std::unique_ptr<ZipArchive> sourceZip_;  // 源 ZIP 归档（模板）
    std::unique_ptr<ZipArchiveWriter> targetZipWriter_;  // 目标 ZIP 写入器
    std::unique_ptr<OpenXmlSlideWriter> slideWriter_;  // 幻灯片写入器
    
    std::string templatePath_;  // 模板文件路径
    std::string outputPath_;  // 输出文件路径（临时）
    bool isOpen_;  // 是否已打开
    
    // 已写入的幻灯片文档映射（路径 -> 文档），用于ClearAllContentSlides
    std::unordered_map<std::string, std::unique_ptr<pugi::xml_document>> writtenSlides_;
};

} // namespace OfficeHelper

