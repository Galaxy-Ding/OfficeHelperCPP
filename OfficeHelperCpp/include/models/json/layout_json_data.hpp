#pragma once

#include <vector>
#include <string>
#include "models/json/shape_json_data.hpp"

namespace OfficeHelper {

struct LayoutJsonData {
    int layoutIndex = 0;
    std::string layoutName;
    std::string layoutId;
    
    // 占位符列表
    std::vector<std::string> placeholders;
    
    // 布局形状列表
    std::vector<ShapeJsonData> shapes;
};

} // namespace OfficeHelper

