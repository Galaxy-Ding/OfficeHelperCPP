#pragma once

#include <vector>
#include <memory>
#include <string>
#include "models/info/slide_info.hpp"
#include "models/info/master_slide_info.hpp"

namespace OfficeHelper {

struct PresentationInfo {
    float slideWidth = 0.0f;
    float slideHeight = 0.0f;
    int slideCount = 0;
    std::vector<std::unique_ptr<SlideInfo>> slides;
    std::vector<MasterSlideInfo> masterSlides;
    
    // 错误信息
    std::string error;
};

} // namespace OfficeHelper

