#pragma once

#include <string>

namespace OfficeHelper {

class WordWriter {
public:
    WordWriter() = default;

    bool WriteFromJson(const std::string& jsonData, const std::string& outputPath) const;

    static bool WriteFromJsonToFile(const std::string& jsonData, const std::string& outputPath);
};

} // namespace OfficeHelper
