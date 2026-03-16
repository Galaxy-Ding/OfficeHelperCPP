#pragma once

#include <string>
#include <vector>

namespace OfficeHelper {

struct TemplateLayoutJson {
    std::string masterName;
    std::string masterId;
    std::string layoutName;
    int layoutIndex = 0;
    std::vector<std::string> placeholders;
};

} // namespace OfficeHelper

