#pragma once

#include "api/compatibility_options.hpp"
#include "models/info/presentation_info.hpp"

#include <string>

namespace OfficeHelper {

class LegacyJsonConverter {
public:
    LegacyJsonConverter() = delete;

    static std::string ConvertToLegacyJson(
        PresentationInfo& info,
        const CompatibilityOptions& options = CompatibilityOptions()
    );
};

} // namespace OfficeHelper

