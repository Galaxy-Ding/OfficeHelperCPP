#pragma once

#include <vector>
#include <memory>
#include <string>

// 前向声明
namespace OfficeHelper {
    class BaseElement;
}

namespace OfficeHelper {

struct SlideInfo {
    int slideIndex = 0;
    int slideNumber = 0;
    std::vector<std::shared_ptr<BaseElement>> elements;
    
    // 标题信息（兼容旧 debug.json 输出）
    std::string title;
    std::string subTitle;
    std::string secondTitle;
    int titleShapeIndex = -1;
    std::string titleShapeName;
    int titleLevel = 0;

    // 布局信息
    std::string layoutName;
    std::string masterName;
    std::string masterId;
    int designIndex = 0;
    int masterIndex = 0;
    int layoutIndex = 0;
};

} // namespace OfficeHelper

