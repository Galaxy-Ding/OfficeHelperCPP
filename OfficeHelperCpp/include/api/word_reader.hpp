#pragma once

#include <string>
#include <nlohmann/json.hpp>

namespace OfficeHelper {

class WordReader {
public:
    WordReader() = default;

    bool Load(const std::string& filePath);
    std::string ToJson() const;
    bool SaveToJson(const std::string& outputPath) const;

    static std::string ReadToJson(const std::string& filePath);

    const std::string& GetFilePath() const { return filePath_; }
    bool IsLoaded() const { return loaded_; }

private:
    std::string filePath_;
    nlohmann::json jsonCache_;
    bool loaded_ = false;
};

} // namespace OfficeHelper
