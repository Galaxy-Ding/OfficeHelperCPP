#pragma once

#include <string>
#include "utils/logger.hpp"

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {

/**
 * 样式读取器
 * 负责提取各种样式信息
 */
class StyleReader {
public:
    StyleReader() = default;
    ~StyleReader() = default;
    
    /**
     * 从 PresentationPart 提取默认文本样式
     * TODO: 实现样式提取
     */
    void ExtractDefaultTextStyle(pugi::xml_node presentationDoc);
    
    /**
     * 从 SlideMasterPart 提取母版样式
     * TODO: 实现样式提取
     */
    void ExtractSlideMasterStyle(pugi::xml_node masterDoc, uint32_t masterId);

private:
    // TODO: 实现样式提取的辅助方法
};

} // namespace OfficeHelper

