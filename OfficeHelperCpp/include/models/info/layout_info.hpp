#pragma once

#include <vector>
#include <string>
#include <memory>

// 前向声明
namespace OfficeHelper {
    class BaseElement;
}

namespace OfficeHelper {

struct LayoutInfo {
    int layoutIndex = 0;
    std::string layoutName;
    std::string layoutId;
    std::string title;
    std::string subTitle;
    std::string secondTitle;
    std::vector<std::string> placeholders;
    std::vector<std::shared_ptr<BaseElement>> shapes;
};

} // namespace OfficeHelper

