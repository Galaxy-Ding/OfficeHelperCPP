#pragma once

#include "api/compatibility_options.hpp"

#include <string>

namespace OfficeHelper {

class JsonDiffValidator {
public:
    JsonDiffValidator() = delete;

    static std::string CompareJson(
        const std::string& generatedJson,
        const std::string& baselineJson,
        const CompareOptions& options = CompareOptions()
    );
};

} // namespace OfficeHelper

