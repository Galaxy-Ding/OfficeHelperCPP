#pragma once

#include <vector>
#include <memory>
#include <string>
#include "models/info/layout_info.hpp"
#include "elements/base_element.hpp"

namespace OfficeHelper {

struct MasterSlideInfo {
    std::string masterId;
    std::string masterName;
    std::vector<std::shared_ptr<BaseElement>> shapes;
    std::vector<LayoutInfo> layouts;
};

} // namespace OfficeHelper

