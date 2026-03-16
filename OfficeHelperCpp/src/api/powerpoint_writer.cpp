#include "api/powerpoint_writer.hpp"
#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include <filesystem>

namespace OfficeHelper {

PowerPointWriter::PowerPointWriter()
    : disposed_(false) {
    converter_ = std::make_unique<JsonToVstoConverter>();
}

PowerPointWriter::~PowerPointWriter() {
    Cleanup();
}

PowerPointWriter::PowerPointWriter(PowerPointWriter&& other) noexcept
    : openXmlWriter_(std::move(other.openXmlWriter_))
    , converter_(std::move(other.converter_))
    , disposed_(other.disposed_)
{
    other.disposed_ = false;
}

PowerPointWriter& PowerPointWriter::operator=(PowerPointWriter&& other) noexcept {
    if (this != &other) {
        Cleanup();
        openXmlWriter_ = std::move(other.openXmlWriter_);
        converter_ = std::move(other.converter_);
        disposed_ = other.disposed_;
        other.disposed_ = false;
    }
    return *this;
}

bool PowerPointWriter::OpenFromTemplate(const std::string& templatePath) {
    if (templatePath.empty()) {
        Logger::Error("模板文件路径不能为空");
        return false;
    }
    
    if (!PathCompat::Exists(templatePath)) {
        Logger::Error("模板文件不存在: " + PathCompat::NormalizeToUtf8(templatePath));
        return false;
    }
    
    try {
        // 创建 OpenXML 写入器
        openXmlWriter_ = std::make_unique<OpenXmlPowerPointWriter>();
        
        // 打开模板文件
        if (!openXmlWriter_->OpenFromTemplate(templatePath)) {
            Logger::Error("打开模板文件失败");
            Cleanup();
            return false;
        }
        
        Logger::Info("成功打开模板文件: " + templatePath);
        return true;
    } catch (const std::exception& ex) {
        Logger::Error("打开模板文件时出错: " + std::string(ex.what()));
        Cleanup();
        return false;
    }
}

bool PowerPointWriter::ClearAllContentSlides() {
    if (!openXmlWriter_ || !openXmlWriter_->IsOpen()) {
        Logger::Error("演示文稿未打开");
        return false;
    }
    
    try {
        // 使用 OpenXML 写入器清除所有内容幻灯片
        if (!openXmlWriter_->ClearAllContentSlides()) {
            Logger::Error("清除所有内容幻灯片失败");
            return false;
        }
        
        Logger::Info("成功清除所有内容幻灯片");
        return true;
    } catch (const std::exception& ex) {
        Logger::Error("清除所有内容幻灯片时出错: " + std::string(ex.what()));
        return false;
    }
}

bool PowerPointWriter::WriteFromJson(const std::string& jsonData) {
    if (jsonData.empty()) {
        Logger::Error("JSON 数据不能为空");
        return false;
    }
    
    try {
        auto presentationData = converter_->ParseJson(jsonData);
        if (presentationData == nullptr) {
            Logger::Error("JSON 解析失败");
            return false;
        }
        
        return WriteFromJsonData(*presentationData);
    } catch (const std::exception& ex) {
        Logger::Error("从 JSON 写入内容失败: " + std::string(ex.what()));
        return false;
    }
}

bool PowerPointWriter::WriteFromJsonData(const PresentationJsonData& jsonData) {
    if (!openXmlWriter_ || !openXmlWriter_->IsOpen()) {
        Logger::Error("演示文稿未打开");
        return false;
    }
    
    try {
        // 使用 OpenXML 写入器写入内容
        if (!openXmlWriter_->WriteFromJsonData(jsonData)) {
            Logger::Error("写入内容失败");
            return false;
        }
        
        Logger::Info("成功写入 " + std::to_string(jsonData.contentSlides.size()) + " 张内容幻灯片");
        return true;
    } catch (const std::exception& ex) {
        Logger::Error("写入内容失败: " + std::string(ex.what()));
        return false;
    }
}

bool PowerPointWriter::SaveAs(const std::string& outputPath) {
    if (!openXmlWriter_ || !openXmlWriter_->IsOpen()) {
        Logger::Error("演示文稿未打开");
        return false;
    }
    
    if (outputPath.empty()) {
        Logger::Error("输出文件路径不能为空");
        return false;
    }
    
    try {
        // 确保输出目录存在
        const std::filesystem::path outPath = PathCompat::FromUtf8OrAcp(outputPath);
        auto dir = outPath.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }
        
        // 使用 OpenXML 写入器保存文件
        if (!openXmlWriter_->SaveAs(PathCompat::ToUtf8String(outPath))) {
            Logger::Error("保存文件失败");
            return false;
        }
        
        Logger::Info("成功保存文件: " + PathCompat::NormalizeToUtf8(outputPath));
        return true;
    } catch (const std::exception& ex) {
        Logger::Error("保存文件时出错: " + std::string(ex.what()));
        return false;
    }
}

void PowerPointWriter::Close() {
    if (openXmlWriter_) {
        openXmlWriter_->Close();
    }
}

void PowerPointWriter::Cleanup() {
    if (disposed_) {
        return;
    }
    
    try {
        Close();
        
        openXmlWriter_.reset();
        converter_.reset();
        
        disposed_ = true;
    } catch (...) {
        // 忽略错误
    }
}

} // namespace OfficeHelper
