#include "core/title/title_config_manager.hpp"

#include "utils/logger.hpp"
#include "utils/path_compat.hpp"

#include <algorithm>
#include <cctype>
#include <filesystem>
#include <fstream>
#include <sstream>
#include <vector>

namespace OfficeHelper {

namespace {

std::string ToLowerAscii(std::string value) {
    std::transform(
        value.begin(),
        value.end(),
        value.begin(),
        [](unsigned char c) { return static_cast<char>(std::tolower(c)); }
    );
    return value;
}

std::string RemoveComment(const std::string& line) {
    const size_t pos = line.find('#');
    if (pos == std::string::npos) {
        return line;
    }
    return line.substr(0, pos);
}

int CountIndent(const std::string& line) {
    int count = 0;
    for (char c : line) {
        if (c == ' ') {
            ++count;
        } else {
            break;
        }
    }
    return count;
}

} // namespace

TitleConfigManager& TitleConfigManager::Instance() {
    static TitleConfigManager manager;
    return manager;
}

TitleConfigManager::TitleConfigManager()
    : currentConfig_(DefaultConfig()) {
}

const TitleDetectionConfig& TitleConfigManager::CurrentConfig() const {
    return currentConfig_;
}

bool TitleConfigManager::LoadFromYaml(const std::string& filePath, const std::string& version) {
    if (filePath.empty()) {
        return false;
    }

    try {
        const std::filesystem::path fsPath = PathCompat::ForRead(filePath);
        std::ifstream input(fsPath, std::ios::in | std::ios::binary);
        if (!input.is_open()) {
            Logger::LogError(
                LogLayer::Core,
                "TitleConfigManager",
                "LoadFromYaml",
                "Cannot open YAML file: " + PathCompat::NormalizeToUtf8(filePath)
            );
            return false;
        }

        std::ostringstream buffer;
        buffer << input.rdbuf();
        const std::string content = buffer.str();
        if (content.empty()) {
            Logger::LogError(
                LogLayer::Core,
                "TitleConfigManager",
                "LoadFromYaml",
                "YAML file is empty: " + PathCompat::NormalizeToUtf8(filePath)
            );
            return false;
        }

        TitleDetectionConfig config;
        if (!ParseYamlContent(content, version, config)) {
            Logger::LogError(
                LogLayer::Core,
                "TitleConfigManager",
                "LoadFromYaml",
                "Failed to parse YAML file: " + filePath
            );
            return false;
        }

        configCache_[config.version] = config;
        currentConfig_ = config;
        loadedPath_ = filePath;
        loadedVersion_ = config.version;
        loaded_ = true;
        return true;
    } catch (const std::exception& ex) {
        Logger::LogError(
            LogLayer::Core,
            "TitleConfigManager",
            "LoadFromYaml",
            std::string("Exception while loading YAML: ") + ex.what()
        );
        return false;
    }
}

bool TitleConfigManager::EnsureLoaded(const std::string& filePath, const std::string& version) {
    if (!filePath.empty()) {
        if (loaded_ && loadedPath_ == filePath) {
            if (version.empty() || loadedVersion_ == version) {
                return true;
            }
        }
        return LoadFromYaml(filePath, version);
    }

    if (loaded_) {
        return true;
    }

    const std::string defaultPath = FindDefaultConfigPath();
    if (!defaultPath.empty() && LoadFromYaml(defaultPath, version)) {
        return true;
    }

    ResetToDefault();
    return true;
}

void TitleConfigManager::ResetToDefault() {
    currentConfig_ = DefaultConfig();
    loadedPath_.clear();
    loadedVersion_ = currentConfig_.version;
    loaded_ = true;
}

TitleDetectionConfig TitleConfigManager::DefaultConfig() {
    TitleDetectionConfig config;
    config.version = "default";
    config.title.boundingBox = {8.0f, 0.6f, 9.4f, 1.4f};
    config.title.fontSize = 27.0f;
    config.title.iouThreshold = 0.3f;
    config.title.fontSizeTolerance = 1.0f;
    config.title.enablePositionDetection = true;
    config.title.enableFontSizeDetection = true;

    config.secondTitle.boundingBox = {0.1f, 2.2f, 5.9f, 1.0f};
    config.secondTitle.fontSize = 20.0f;
    config.secondTitle.iouThreshold = 0.3f;
    config.secondTitle.fontSizeTolerance = 1.0f;
    config.secondTitle.enablePositionDetection = true;
    config.secondTitle.enableFontSizeDetection = true;
    config.readPictureData = false;
    return config;
}

bool TitleConfigManager::ParseYamlContent(
    const std::string& content,
    const std::string& requestedVersion,
    TitleDetectionConfig& parsedConfig
) {
    std::unordered_map<std::string, std::unordered_map<std::string, std::string>> versions;
    std::string defaultVersion;
    std::string currentVersion;
    std::string currentObjectKey;

    std::istringstream stream(content);
    std::string line;
    while (std::getline(stream, line)) {
        const std::string uncommented = RemoveComment(line);
        const std::string trimmed = Trim(uncommented);
        if (trimmed.empty()) {
            continue;
        }

        const int indent = CountIndent(uncommented);
        const size_t colonPos = trimmed.find(':');
        if (colonPos == std::string::npos) {
            continue;
        }

        const std::string rawKey = Trim(trimmed.substr(0, colonPos));
        const std::string rawValue = Trim(trimmed.substr(colonPos + 1));
        if (rawKey.empty()) {
            continue;
        }

        if (indent == 0 && rawKey == "versions") {
            continue;
        }

        if (indent == 2) {
            if (rawKey == "default") {
                defaultVersion = StripQuotes(rawValue);
                continue;
            }

            currentVersion = rawKey;
            currentObjectKey.clear();
            versions[currentVersion];
            continue;
        }

        if (indent == 4 && !currentVersion.empty()) {
            if (!rawValue.empty()) {
                versions[currentVersion][rawKey] = StripQuotes(rawValue);
                currentObjectKey.clear();
            } else {
                currentObjectKey = rawKey;
            }
            continue;
        }

        if (indent >= 6 && !currentVersion.empty() && !currentObjectKey.empty()) {
            versions[currentVersion][currentObjectKey + "." + rawKey] = StripQuotes(rawValue);
            continue;
        }
    }

    std::string targetVersion = requestedVersion;
    if (targetVersion.empty()) {
        targetVersion = defaultVersion.empty() ? "v1" : defaultVersion;
    }
    if (versions.find(targetVersion) == versions.end()) {
        if (!versions.empty()) {
            targetVersion = versions.begin()->first;
        } else {
            return false;
        }
    }

    TitleDetectionConfig config = DefaultConfig();
    config.version = targetVersion;
    const auto& map = versions[targetVersion];

    auto parseLevel = [&](const std::string& prefix, TitleLevelConfig& level) {
        auto it = map.find(prefix);
        if (it != map.end()) {
            ParseArray4(it->second, level.boundingBox);
        }

        const std::string sizeKey = prefix + "_size";
        float scalarSize = 0.0f;
        if (map.find(sizeKey + ".min") != map.end() && map.find(sizeKey + ".max") != map.end()) {
            float minValue = 0.0f;
            float maxValue = 0.0f;
            if (TryParseFloat(map.at(sizeKey + ".min"), minValue) &&
                TryParseFloat(map.at(sizeKey + ".max"), maxValue)) {
                level.fontSize = (minValue + maxValue) * 0.5f;
            }
            if (map.find(sizeKey + ".tolerance") != map.end()) {
                float tolerance = 0.0f;
                if (TryParseFloat(map.at(sizeKey + ".tolerance"), tolerance)) {
                    level.fontSizeTolerance = tolerance;
                }
            }
        } else if (map.find(sizeKey) != map.end() && TryParseFloat(map.at(sizeKey), scalarSize)) {
            level.fontSize = scalarSize;
        }
    };

    parseLevel("title", config.title);
    parseLevel("second_title", config.secondTitle);

    auto iouIt = map.find("iou_threshold");
    if (iouIt != map.end()) {
        float value = 0.0f;
        if (TryParseFloat(iouIt->second, value)) {
            config.title.iouThreshold = value;
        }
    }

    auto secondIouIt = map.find("second_title_iou_threshold");
    if (secondIouIt != map.end()) {
        float value = 0.0f;
        if (TryParseFloat(secondIouIt->second, value)) {
            config.secondTitle.iouThreshold = value;
        }
    }

    auto readPictureIt = map.find("read_picture_data");
    if (readPictureIt != map.end()) {
        config.readPictureData = ParseBool(readPictureIt->second, false);
    }

    parsedConfig = config;
    return true;
}

std::string TitleConfigManager::FindDefaultConfigPath() {
    std::vector<std::filesystem::path> candidates;
    std::filesystem::path cursor = std::filesystem::current_path();

    for (int i = 0; i < 8; ++i) {
        candidates.push_back(cursor / "config" / "title_positions_new.yaml");
        candidates.push_back(cursor / "OfficeHelperCpp" / "config" / "title_positions_new.yaml");
        candidates.push_back(cursor / "examples" / "templates" / "title_positions_new.yaml");
        if (!cursor.has_parent_path()) {
            break;
        }
        cursor = cursor.parent_path();
    }

    for (const auto& candidate : candidates) {
        if (std::filesystem::exists(candidate) && std::filesystem::is_regular_file(candidate)) {
            return candidate.string();
        }
    }

    return "";
}

std::string TitleConfigManager::Trim(const std::string& value) {
    size_t begin = 0;
    while (begin < value.size() && std::isspace(static_cast<unsigned char>(value[begin]))) {
        ++begin;
    }
    size_t end = value.size();
    while (end > begin && std::isspace(static_cast<unsigned char>(value[end - 1]))) {
        --end;
    }
    return value.substr(begin, end - begin);
}

std::string TitleConfigManager::StripQuotes(const std::string& value) {
    const std::string trimmed = Trim(value);
    if (trimmed.size() >= 2) {
        const char first = trimmed.front();
        const char last = trimmed.back();
        if ((first == '"' && last == '"') || (first == '\'' && last == '\'')) {
            return trimmed.substr(1, trimmed.size() - 2);
        }
    }
    return trimmed;
}

bool TitleConfigManager::ParseArray4(const std::string& value, std::array<float, 4>& output) {
    std::string raw = Trim(value);
    if (raw.empty() || raw.front() != '[' || raw.back() != ']') {
        return false;
    }
    raw = raw.substr(1, raw.size() - 2);

    std::array<float, 4> parsed {0.0f, 0.0f, 0.0f, 0.0f};
    std::istringstream stream(raw);
    std::string token;
    int index = 0;
    while (std::getline(stream, token, ',')) {
        if (index >= 4) {
            return false;
        }
        float v = 0.0f;
        if (!TryParseFloat(token, v)) {
            return false;
        }
        parsed[static_cast<size_t>(index)] = v;
        ++index;
    }
    if (index != 4) {
        return false;
    }

    output = parsed;
    return true;
}

bool TitleConfigManager::ParseBool(const std::string& value, bool defaultValue) {
    const std::string lowered = ToLowerAscii(Trim(value));
    if (lowered == "true" || lowered == "1" || lowered == "yes" || lowered == "on") {
        return true;
    }
    if (lowered == "false" || lowered == "0" || lowered == "no" || lowered == "off") {
        return false;
    }
    return defaultValue;
}

bool TitleConfigManager::TryParseFloat(const std::string& value, float& output) {
    try {
        output = std::stof(Trim(value));
        return true;
    } catch (...) {
        return false;
    }
}

} // namespace OfficeHelper
