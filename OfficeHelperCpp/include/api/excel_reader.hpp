#pragma once

#include <string>
#include <nlohmann/json.hpp>

#include "api/excel_read_options.hpp"

namespace OfficeHelper {

class ExcelReader {
public:
    ExcelReader() = default;

    bool Load(const std::string& filePath);
    bool Load(const std::string& filePath, const ExcelReadOptions& options);
    std::string ToJson() const;
    bool SaveToJson(const std::string& outputPath) const;

    static std::string ReadToJson(const std::string& filePath);
    static std::string ReadToJson(const std::string& filePath, const ExcelReadOptions& options);

    const std::string& GetFilePath() const { return filePath_; }
    bool IsLoaded() const { return loaded_; }

private:
    std::string filePath_;
    nlohmann::json jsonCache_;
    bool loaded_ = false;
};

} // namespace OfficeHelper
