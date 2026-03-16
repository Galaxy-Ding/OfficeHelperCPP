#pragma once

#include <vector>
#include <string>
#include "models/json/shape_json_data.hpp"

namespace OfficeHelper {

struct SlideJsonData {
    int pageNumber = 0;
    std::string title;
    std::string subTitle;
    
    // 布局信息
    std::string layoutName;
    std::string masterName;
    std::string masterId;
    int layoutIndex = 0;
    
    // 形状列表
    std::vector<ShapeJsonData> shapes;

    // 回环写回优化：提取阶段写入，创建阶段用于判断是否未改动
    std::string sourceSignature;
    std::string currentSignature;
};

} // namespace OfficeHelper

