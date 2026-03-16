#pragma once

#include <vector>
#include <string>
#include "models/json/shape_json_data.hpp"
#include "models/json/layout_json_data.hpp"

namespace OfficeHelper {

struct MasterSlideJsonData {
    std::string masterId;
    std::string masterName;
    
    // 母版本身的形状列表
    std::vector<ShapeJsonData> shapes;
    
    // 该母版下的所有布局
    std::vector<LayoutJsonData> layouts;
};

} // namespace OfficeHelper

