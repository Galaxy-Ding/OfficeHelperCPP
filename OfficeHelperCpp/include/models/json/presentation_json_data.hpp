#pragma once

#include <vector>
#include <string>
#include "models/json/slide_json_data.hpp"
#include "models/json/master_slide_json_data.hpp"
#include "models/json/default_text_style_json_data.hpp"
#include "models/json/slide_master_style_json_data.hpp"

namespace OfficeHelper {

struct PresentationJsonData {
    std::vector<MasterSlideJsonData> masterSlides;
    std::vector<SlideJsonData> contentSlides;
    
    // 演示文稿默认文本样式
    DefaultTextStyleJsonData defaultTextStyle;
    
    // 母版样式数据
    std::vector<SlideMasterStyleJsonData> slideMasterStyles;
    
    // 幻灯片尺寸（厘米）
    float slideWidth = 25.4f;
    float slideHeight = 19.05f;
};

} // namespace OfficeHelper

