#include "core/writers/openxml_powerpoint_writer.hpp"
#include "utils/zip_archive.hpp"
#include "utils/zip_archive_writer.hpp"
#include "core/writers/openxml_slide_writer.hpp"
#include "utils/openxml_helper.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include <pugixml.hpp>
#include <filesystem>
#include <algorithm>
#include <sstream>
#include <stdexcept>
#include <ctime>

namespace OfficeHelper {

OpenXmlPowerPointWriter::OpenXmlPowerPointWriter()
    : isOpen_(false)
{
}

OpenXmlPowerPointWriter::~OpenXmlPowerPointWriter() {
    Cleanup();
}

OpenXmlPowerPointWriter::OpenXmlPowerPointWriter(OpenXmlPowerPointWriter&& other) noexcept
    : sourceZip_(std::move(other.sourceZip_))
    , targetZipWriter_(std::move(other.targetZipWriter_))
    , slideWriter_(std::move(other.slideWriter_))
    , templatePath_(std::move(other.templatePath_))
    , outputPath_(std::move(other.outputPath_))
    , isOpen_(other.isOpen_)
{
    other.isOpen_ = false;
}

OpenXmlPowerPointWriter& OpenXmlPowerPointWriter::operator=(OpenXmlPowerPointWriter&& other) noexcept {
    if (this != &other) {
        Cleanup();
        sourceZip_ = std::move(other.sourceZip_);
        targetZipWriter_ = std::move(other.targetZipWriter_);
        slideWriter_ = std::move(other.slideWriter_);
        templatePath_ = std::move(other.templatePath_);
        outputPath_ = std::move(other.outputPath_);
        isOpen_ = other.isOpen_;
        other.isOpen_ = false;
    }
    return *this;
}

bool OpenXmlPowerPointWriter::OpenFromTemplate(const std::string& templatePath) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
        "templatePath=" + templatePath);
    
    if (templatePath.empty()) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
            "模板文件路径不能为空");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
        return false;
    }
    
    if (!PathCompat::Exists(templatePath)) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
            "模板文件不存在: " + PathCompat::NormalizeToUtf8(templatePath));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
        return false;
    }
    
    try {
        // 1. 打开源 ZIP（模板）
        const std::string templateUtf8 = PathCompat::ToUtf8String(PathCompat::ForRead(templatePath));
        sourceZip_ = std::make_unique<ZipArchive>(templateUtf8);
        if (!sourceZip_->IsValid()) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
                "无法打开模板文件: " + PathCompat::NormalizeToUtf8(templatePath));
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
            return false;
        }
        
        // 2. 创建临时输出文件路径
        std::filesystem::path templatePathObj = PathCompat::ForRead(templatePath);
        std::filesystem::path tempDir = std::filesystem::temp_directory_path();
        outputPath_ = (tempDir / ("temp_pptx_" + std::to_string(std::time(nullptr)) + ".pptx")).string();
        
        // 3. 创建目标 ZIP 写入器
        targetZipWriter_ = std::make_unique<ZipArchiveWriter>();
        if (!targetZipWriter_->Create(outputPath_)) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
                "无法创建输出文件: " + outputPath_);
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
            return false;
        }
        
        // 4. 从模板复制所有必要的文件
        if (!CopyTemplateFiles()) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
                "复制模板文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
            return false;
        }
        
        // 5. 创建幻灯片写入器
        slideWriter_ = std::make_unique<OpenXmlSlideWriter>(
            sourceZip_.get(),
            targetZipWriter_.get()
        );
        
        templatePath_ = templateUtf8;
        isOpen_ = true;
        
        Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "OpenFromTemplate",
            "成功打开模板文件: " + PathCompat::NormalizeToUtf8(templatePath));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate",
            "打开模板文件时出错: " + std::string(ex.what()));
        Cleanup();
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "OpenFromTemplate", "失败");
        return false;
    }
}

bool OpenXmlPowerPointWriter::WriteFromJsonData(const PresentationJsonData& jsonData) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "");
    
    if (!isOpen_ || !targetZipWriter_ || !slideWriter_) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData",
            "演示文稿未打开");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "失败");
        return false;
    }
    
    try {
        // 1. 读取 presentation.xml
        auto presentationDoc = ReadPresentationXml();
        if (!presentationDoc) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData",
                "无法读取 presentation.xml");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "失败");
            return false;
        }
        
        // 2. 写入内容幻灯片
        if (!jsonData.contentSlides.empty()) {
            slideWriter_->WriteSlides(jsonData.contentSlides, *presentationDoc, writtenSlides_);
            Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "WriteFromJsonData",
                "成功写入 " + std::to_string(jsonData.contentSlides.size()) + " 张内容幻灯片");
        } else {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "OpenXmlPowerPointWriter", "WriteFromJsonData",
                "没有内容幻灯片需要写入");
        }
        
        // 3. 写入 presentation.xml
        // 若无 presentation 级改动，直接透传模板原文件，避免无意义格式差异。
        if (slideWriter_->HasPresentationChanges()) {
            if (!WritePresentationXml(*presentationDoc)) {
                Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData",
                    "写入 presentation.xml 失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "失败");
                return false;
            }
        } else {
            std::string originalPresentationXml = sourceZip_->ReadFile("ppt/presentation.xml");
            if (originalPresentationXml.empty() ||
                !targetZipWriter_->WriteFile("ppt/presentation.xml", originalPresentationXml)) {
                Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData",
                    "透传 presentation.xml 失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "失败");
                return false;
            }
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData",
            "写入内容失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WriteFromJsonData", "失败");
        return false;
    }
}

bool OpenXmlPowerPointWriter::SaveAs(const std::string& outputPath) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs",
        "outputPath=" + outputPath);
    
    if (!isOpen_ || !targetZipWriter_) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs",
            "演示文稿未打开");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs", "失败");
        return false;
    }
    
    if (outputPath.empty()) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs",
            "输出文件路径不能为空");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs", "失败");
        return false;
    }
    
    try {
        // 1. 关闭 ZIP 文件
        if (!targetZipWriter_->Close()) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs",
                "关闭 ZIP 文件失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs", "失败");
            return false;
        }
        
        // 2. 将临时文件复制到目标路径
        if (outputPath_ != outputPath) {
            const std::filesystem::path dstPath = PathCompat::FromUtf8OrAcp(outputPath);
            const std::filesystem::path srcPath = PathCompat::ForRead(outputPath_);

            const std::filesystem::path dir = dstPath.parent_path();
            if (!dir.empty() && !std::filesystem::exists(dir)) {
                std::error_code ec;
                (void)std::filesystem::create_directories(dir, ec);
            }

            std::error_code ec;
            if (std::filesystem::exists(dstPath, ec) && !ec) {
                ec.clear();
                (void)std::filesystem::remove(dstPath, ec);
            }
            ec.clear();
            std::filesystem::copy_file(srcPath, dstPath, std::filesystem::copy_options::overwrite_existing, ec);
            if (ec) {
                throw std::runtime_error("copy_file failed");
            }
            Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "SaveAs",
                "文件已保存到: " + PathCompat::NormalizeToUtf8(outputPath));
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs",
            "保存文件时出错: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "SaveAs", "失败");
        return false;
    }
}

void OpenXmlPowerPointWriter::Close() {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "Close", "");
    Cleanup();
    Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "Close", "成功");
}

bool OpenXmlPowerPointWriter::CopyTemplateFiles() {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles", "");
    
    if (!sourceZip_ || !sourceZip_->IsValid() || !targetZipWriter_ || !targetZipWriter_->IsValid()) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles",
            "ZIP 归档无效");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles", "失败");
        return false;
    }
    
    try {
        // 获取模板中的所有文件
        std::vector<std::string> files = sourceZip_->ListFiles();
        
        int copiedCount = 0;
        int skippedCount = 0;
        
        for (const auto& filePath : files) {
            // 跳过 slides 目录下的文件（这些将由我们创建）
            if (filePath.find("ppt/slides/slide") == 0) {
                skippedCount++;
                continue;
            }

            // 跳过 slides 目录下的关系文件（由 slide writer 重新生成）
            if (filePath.find("ppt/slides/_rels/") == 0) {
                skippedCount++;
                continue;
            }

            // 跳过 presentation.xml（后续统一写入，避免重复条目）
            if (filePath == "ppt/presentation.xml") {
                skippedCount++;
                continue;
            }
            
            // 复制文件
            if (targetZipWriter_->CopyFileFromArchive(*sourceZip_, filePath)) {
                copiedCount++;
            } else {
                Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "OpenXmlPowerPointWriter", "CopyTemplateFiles",
                    "复制文件失败: " + filePath);
            }
        }
        
        Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "CopyTemplateFiles",
            "已复制 " + std::to_string(copiedCount) + " 个文件，跳过 " + std::to_string(skippedCount) + " 个文件");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles",
            "复制模板文件时出错: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "CopyTemplateFiles", "失败");
        return false;
    }
}

std::unique_ptr<pugi::xml_document> OpenXmlPowerPointWriter::ReadPresentationXml() {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "");
    
    if (!targetZipWriter_ || !targetZipWriter_->IsValid()) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml",
            "ZIP 写入器无效");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "失败");
        return nullptr;
    }
    
    try {
        // 从源 ZIP 读取 presentation.xml（因为我们已经复制了它）
        if (!sourceZip_ || !sourceZip_->IsValid()) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml",
                "源 ZIP 归档无效");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "失败");
            return nullptr;
        }
        
        std::string presentationXml = sourceZip_->ReadFile("ppt/presentation.xml");
        if (presentationXml.empty()) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml",
                "无法读取 presentation.xml");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "失败");
            return nullptr;
        }
        
        auto doc = std::make_unique<pugi::xml_document>();
        if (!doc->load_string(presentationXml.c_str())) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml",
                "解析 presentation.xml 失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "失败");
            return nullptr;
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "成功");
        return doc;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml",
            "读取 presentation.xml 时出错: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ReadPresentationXml", "失败");
        return nullptr;
    }
}

bool OpenXmlPowerPointWriter::WritePresentationXml(pugi::xml_document& doc) {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml", "");
    
    if (!targetZipWriter_ || !targetZipWriter_->IsValid()) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml",
            "ZIP 写入器无效");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml", "失败");
        return false;
    }
    
    try {
        std::string presentationXml = OpenXmlHelper::DocumentToString(doc, true);
        if (!targetZipWriter_->WriteFile("ppt/presentation.xml", presentationXml)) {
            Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml",
                "写入 presentation.xml 失败");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml", "失败");
            return false;
        }
        
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml",
            "写入 presentation.xml 时出错: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "WritePresentationXml", "失败");
        return false;
    }
}

bool OpenXmlPowerPointWriter::ClearAllContentSlides() {
    Logger::LogEnter(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "");
    
    if (!isOpen_ || !targetZipWriter_ || !slideWriter_) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
            "演示文稿未打开");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "失败");
        return false;
    }
    
    try {
        // 如果已写入的幻灯片映射为空，尝试从关系文件读取
        if (writtenSlides_.empty()) {
            // 读取 presentation.xml.rels 关系文件
            std::string relsXml = sourceZip_->ReadFile("ppt/_rels/presentation.xml.rels");
            if (relsXml.empty()) {
                Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
                    "无法读取 presentation.xml.rels，且没有已写入的幻灯片");
                Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "成功");
                return true;
            }
            
            pugi::xml_document relsDoc;
            if (!relsDoc.load_string(relsXml.c_str())) {
                Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
                    "解析 presentation.xml.rels 失败");
                Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "失败");
                return false;
            }
            
            // 查找所有幻灯片关系
            pugi::xpath_node_set slideRelations = relsDoc.select_nodes(
                "//Relationship[@Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide']"
            );
            
            // 从源ZIP读取幻灯片文件（模板中的幻灯片）
            for (pugi::xpath_node slideRel : slideRelations) {
                std::string slidePath = slideRel.node().attribute("Target").as_string("");
                if (slidePath.empty()) {
                    continue;
                }
                
                // 确保路径以 "ppt/" 开头
                std::string fullPath = slidePath;
                if (fullPath.find("ppt/") != 0) {
                    fullPath = "ppt/" + fullPath;
                }
                
                // 从源ZIP读取幻灯片文件
                std::string slideXml = sourceZip_->ReadFile(fullPath);
                if (!slideXml.empty()) {
                    auto slideDoc = std::make_unique<pugi::xml_document>();
                    if (slideDoc->load_string(slideXml.c_str())) {
                        writtenSlides_[fullPath] = std::move(slideDoc);
                    }
                }
            }
        }
        
        if (writtenSlides_.empty()) {
            Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
                "未找到任何幻灯片");
            Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "成功");
            return true;
        }
        
        // 遍历所有已写入的幻灯片，清除内容
        int clearedCount = 0;
        for (auto& [slidePath, slideDoc] : writtenSlides_) {
            if (!slideDoc) {
                continue;
            }
            
            // 清除幻灯片内容
            slideWriter_->ClearSlideContent(*slideDoc);
            
            // 保存更新后的幻灯片文件
            std::string updatedSlideXml = OpenXmlHelper::DocumentToString(*slideDoc, true);
            if (targetZipWriter_->WriteFile(slidePath, updatedSlideXml)) {
                clearedCount++;
                Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
                    "已清除幻灯片: " + slidePath);
            } else {
                Logger::LogCore(LogLevel::Warning, ProcessNode::Step, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
                    "保存幻灯片文件失败: " + slidePath);
            }
        }
        
        Logger::LogCore(LogLevel::Info, ProcessNode::Step, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
            "已清除 " + std::to_string(clearedCount) + " 张幻灯片的内容");
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "成功");
        return true;
        
    } catch (const std::exception& ex) {
        Logger::LogError(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides",
            "清除所有内容幻灯片失败: " + std::string(ex.what()));
        Logger::LogExit(LogLayer::Core, "OpenXmlPowerPointWriter", "ClearAllContentSlides", "失败");
        return false;
    }
}

void OpenXmlPowerPointWriter::Cleanup() {
    if (targetZipWriter_) {
        targetZipWriter_->Close();
        targetZipWriter_.reset();
    }
    
    if (!outputPath_.empty() && PathCompat::Exists(outputPath_)) {
        try {
            std::error_code ec;
            (void)std::filesystem::remove(PathCompat::ForRead(outputPath_), ec);
        } catch (...) {
            // 忽略删除临时文件时的错误
        }
        outputPath_.clear();
    }
    
    sourceZip_.reset();
    slideWriter_.reset();
    writtenSlides_.clear();  // 清理已写入的幻灯片文档
    templatePath_.clear();
    isOpen_ = false;
}

} // namespace OfficeHelper

