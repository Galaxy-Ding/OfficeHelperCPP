#pragma once

#include "core/title/title_detection_config.hpp"

#include <string>
#include <unordered_map>

namespace OfficeHelper {

class TitleConfigManager {
public:
    static TitleConfigManager& Instance();

    const TitleDetectionConfig& CurrentConfig() const;

    bool LoadFromYaml(const std::string& filePath, const std::string& version = "");
    bool EnsureLoaded(const std::string& filePath = "", const std::string& version = "");
    void ResetToDefault();

private:
    TitleConfigManager();

    TitleConfigManager(const TitleConfigManager&) = delete;
    TitleConfigManager& operator=(const TitleConfigManager&) = delete;

    static TitleDetectionConfig DefaultConfig();
    bool ParseYamlContent(
        const std::string& content,
        const std::string& requestedVersion,
        TitleDetectionConfig& parsedConfig
    );
    static std::string FindDefaultConfigPath();
    static std::string Trim(const std::string& value);
    static std::string StripQuotes(const std::string& value);
    static bool ParseArray4(const std::string& value, std::array<float, 4>& output);
    static bool ParseBool(const std::string& value, bool defaultValue);
    static bool TryParseFloat(const std::string& value, float& output);

    TitleDetectionConfig currentConfig_;
    std::unordered_map<std::string, TitleDetectionConfig> configCache_;
    std::string loadedPath_;
    std::string loadedVersion_;
    bool loaded_ = false;
};

} // namespace OfficeHelper

