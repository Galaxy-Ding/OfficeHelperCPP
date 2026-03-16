#include "core/readers/style_reader.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>

namespace OfficeHelper {

void StyleReader::ExtractDefaultTextStyle(pugi::xml_node presentationDoc) {
    Logger::LogEnter(LogLayer::Core, "StyleReader", "ExtractDefaultTextStyle", "");
    
    // TODO: 实现默认文本样式提取
    // 目前先留空，后续实现
    
    Logger::LogExit(LogLayer::Core, "StyleReader", "ExtractDefaultTextStyle", "成功");
}

void StyleReader::ExtractSlideMasterStyle(pugi::xml_node masterDoc, uint32_t masterId) {
    Logger::LogEnter(LogLayer::Core, "StyleReader", "ExtractSlideMasterStyle",
        "masterId=" + std::to_string(masterId));
    
    // TODO: 实现母版样式提取
    // 目前先留空，后续实现
    
    Logger::LogExit(LogLayer::Core, "StyleReader", "ExtractSlideMasterStyle", "成功");
}

} // namespace OfficeHelper

