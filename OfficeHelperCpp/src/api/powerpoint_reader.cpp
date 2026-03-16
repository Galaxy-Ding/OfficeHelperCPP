#include "api/powerpoint_reader.hpp"

#include "core/converters/json_converter.hpp"
#include "core/converters/legacy_json_converter.hpp"
#include "core/title/title_config_manager.hpp"
#include "utils/path_compat.hpp"

#include <algorithm>
#include <filesystem>
#include <fstream>
#include <nlohmann/json.hpp>

namespace OfficeHelper {

namespace {

std::string MakeErrorJson(const std::string& message) {
    nlohmann::json err = {
        {"error", message}
    };
    return err.dump();
}

} // namespace

PowerPointReader::PowerPointReader()
    : reader_(std::make_unique<PresentationReader>()) {
}

PowerPointReader::~PowerPointReader() = default;

bool PowerPointReader::Load(const std::string& filePath) {
    return Load(filePath, CompatibilityOptions());
}

bool PowerPointReader::Load(const std::string& filePath, const CompatibilityOptions& options) {
    if (filePath.empty()) {
        return false;
    }
    if (!PathCompat::Exists(filePath)) {
        return false;
    }

    try {
        filePath_ = filePath;
        TitleConfigManager::Instance().EnsureLoaded(options.titleYamlPath, options.titleConfigVersion);
        info_ = reader_->ReadPresentation(filePath);
        return info_ != nullptr && info_->error.empty();
    } catch (...) {
        return false;
    }
}

bool PowerPointReader::Reload() {
    if (filePath_.empty()) {
        return false;
    }
    return Load(filePath_);
}

std::string PowerPointReader::ToJson() const {
    if (info_ == nullptr) {
        return MakeErrorJson("未加载文件");
    }
    return JsonConverter::ConvertToJson(*info_);
}

std::string PowerPointReader::ToJsonWithCompatView(const CompatibilityOptions& options) const {
    if (info_ == nullptr) {
        return MakeErrorJson("未加载文件");
    }
    return JsonConverter::ConvertToJsonWithCompatView(*info_, options);
}

std::string PowerPointReader::ToLegacyJson(const CompatibilityOptions& options) const {
    if (info_ == nullptr) {
        return MakeErrorJson("未加载文件");
    }

    auto& mutableInfo = const_cast<PresentationInfo&>(*info_);
    return LegacyJsonConverter::ConvertToLegacyJson(mutableInfo, options);
}

bool PowerPointReader::SaveToJson(const std::string& outputPath) const {
    if (info_ == nullptr || outputPath.empty()) {
        return false;
    }

    try {
        const std::string json = JsonConverter::ConvertToJson(*info_);

        const std::filesystem::path outPath = PathCompat::FromUtf8OrAcp(outputPath);
        auto dir = outPath.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }

        std::ofstream file(outPath, std::ios::out | std::ios::trunc);
        if (!file.is_open()) {
            return false;
        }

        file << json;
        return true;
    } catch (...) {
        return false;
    }
}

bool PowerPointReader::SaveToJsonWithCompatView(
    const std::string& outputPath,
    const CompatibilityOptions& options
) const {
    if (info_ == nullptr || outputPath.empty()) {
        return false;
    }

    try {
        const std::string json = ToJsonWithCompatView(options);

        const std::filesystem::path outPath = PathCompat::FromUtf8OrAcp(outputPath);
        auto dir = outPath.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }

        std::ofstream file(outPath, std::ios::out | std::ios::trunc);
        if (!file.is_open()) {
            return false;
        }

        file << json;
        return true;
    } catch (...) {
        return false;
    }
}

bool PowerPointReader::SaveToLegacyJson(
    const std::string& outputPath,
    const CompatibilityOptions& options
) const {
    if (info_ == nullptr || outputPath.empty()) {
        return false;
    }

    try {
        const std::string json = ToLegacyJson(options);

        const std::filesystem::path outPath = PathCompat::FromUtf8OrAcp(outputPath);
        auto dir = outPath.parent_path();
        if (!dir.empty() && !std::filesystem::exists(dir)) {
            std::filesystem::create_directories(dir);
        }

        std::ofstream file(outPath, std::ios::out | std::ios::trunc);
        if (!file.is_open()) {
            return false;
        }

        file << json;
        return true;
    } catch (...) {
        return false;
    }
}

std::vector<std::shared_ptr<BaseElement>> PowerPointReader::GetPageElements(int pageNumber) const {
    std::vector<std::shared_ptr<BaseElement>> result;
    if (info_ == nullptr || info_->slides.empty()) {
        return result;
    }

    auto it = std::find_if(
        info_->slides.begin(),
        info_->slides.end(),
        [pageNumber](const std::unique_ptr<SlideInfo>& slide) {
            return slide->slideNumber == pageNumber;
        }
    );

    if (it != info_->slides.end()) {
        result = (*it)->elements;
    }
    return result;
}

std::vector<std::shared_ptr<BaseElement>> PowerPointReader::GetAllElements() const {
    std::vector<std::shared_ptr<BaseElement>> result;
    if (info_ == nullptr || info_->slides.empty()) {
        return result;
    }

    for (const auto& slide : info_->slides) {
        result.insert(result.end(), slide->elements.begin(), slide->elements.end());
    }
    return result;
}

std::string PowerPointReader::ReadToJson(const std::string& filePath) {
    if (filePath.empty()) {
        return MakeErrorJson("文件路径不能为空");
    }
    if (!PathCompat::Exists(filePath)) {
        return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
    }

    try {
        PresentationReader reader;
        auto info = reader.ReadPresentation(filePath);
        if (info == nullptr || !info->error.empty()) {
            return MakeErrorJson("读取文件失败");
        }
        return JsonConverter::ConvertToJson(*info);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("读取文件时出错: ") + ex.what());
    }
}

std::string PowerPointReader::ReadToJsonWithCompatView(
    const std::string& filePath,
    const CompatibilityOptions& options
) {
    if (filePath.empty()) {
        return MakeErrorJson("文件路径不能为空");
    }
    if (!PathCompat::Exists(filePath)) {
        return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
    }

    try {
        PresentationReader reader;
        TitleConfigManager::Instance().EnsureLoaded(options.titleYamlPath, options.titleConfigVersion);
        auto info = reader.ReadPresentation(filePath);
        if (info == nullptr || !info->error.empty()) {
            return MakeErrorJson("读取文件失败");
        }
        return JsonConverter::ConvertToJsonWithCompatView(*info, options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("读取文件时出错: ") + ex.what());
    }
}

std::string PowerPointReader::ReadToLegacyJson(
    const std::string& filePath,
    const CompatibilityOptions& options
) {
    if (filePath.empty()) {
        return MakeErrorJson("文件路径不能为空");
    }
    if (!PathCompat::Exists(filePath)) {
        return MakeErrorJson("文件不存在: " + PathCompat::NormalizeToUtf8(filePath));
    }

    try {
        PresentationReader reader;
        TitleConfigManager::Instance().EnsureLoaded(options.titleYamlPath, options.titleConfigVersion);
        auto info = reader.ReadPresentation(filePath);
        if (info == nullptr || !info->error.empty()) {
            return MakeErrorJson("读取文件失败");
        }
        return LegacyJsonConverter::ConvertToLegacyJson(*info, options);
    } catch (const std::exception& ex) {
        return MakeErrorJson(std::string("读取文件时出错: ") + ex.what());
    }
}

std::unique_ptr<PresentationInfo> PowerPointReader::Read(const std::string& filePath) {
    if (filePath.empty()) {
        auto info = std::make_unique<PresentationInfo>();
        info->error = "文件路径不能为空";
        return info;
    }

    if (!PathCompat::Exists(filePath)) {
        auto info = std::make_unique<PresentationInfo>();
        info->error = "文件不存在: " + PathCompat::NormalizeToUtf8(filePath);
        return info;
    }

    try {
        PresentationReader reader;
        return reader.ReadPresentation(filePath);
    } catch (const std::exception& ex) {
        auto info = std::make_unique<PresentationInfo>();
        info->error = "读取文件时出错: " + std::string(ex.what());
        return info;
    }
}

} // namespace OfficeHelper
