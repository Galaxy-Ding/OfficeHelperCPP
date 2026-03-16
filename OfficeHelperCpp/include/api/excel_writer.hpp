#pragma once

#include <string>

namespace OfficeHelper {

class ExcelWriter {
public:
    ExcelWriter() = default;

    bool WriteFromJson(const std::string& jsonData, const std::string& outputPath) const;
    bool WriteFromJson(
        const std::string& jsonData,
        const std::string& outputPath,
        const std::string& jsonBaseDir
    ) const;

    static bool WriteFromJsonToFile(const std::string& jsonData, const std::string& outputPath);
    static bool WriteFromJsonFile(const std::string& jsonPath, const std::string& outputPath);
};

} // namespace OfficeHelper
