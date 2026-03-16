#pragma once

#include <string>
#include <memory>
#include "models/info/presentation_info.hpp"
#include "api/compatibility_options.hpp"

namespace OfficeHelper {

/**
 * JSON转换器
 * 将PresentationInfo转换为JSON字符串
 */
class JsonConverter {
public:
    JsonConverter() = delete; // 静态类
    
    /**
     * 转换为JSON字符串
     * @param info PresentationInfo对象
     * @return JSON字符串
     */
    static std::string ConvertToJson(const PresentationInfo& info);
    
    /**
     * 转换为JSON字符串（带错误信息）
     * @param info PresentationInfo指针
     * @return JSON字符串
     */
    static std::string ConvertToJson(const PresentationInfo* info);

    /**
     * 转换为 canonical JSON，并追加 compat_view（用于与 legacy 结构对齐分析）
     */
    static std::string ConvertToJsonWithCompatView(
        const PresentationInfo& info,
        const CompatibilityOptions& options = CompatibilityOptions()
    );

    static std::string ConvertToJsonWithCompatView(
        const PresentationInfo* info,
        const CompatibilityOptions& options = CompatibilityOptions()
    );

private:
    /**
     * 转换幻灯片为JSON
     */
    static std::string ConvertSlideToJson(const SlideInfo& slide);
    
    /**
     * 转换母版幻灯片为JSON
     */
    static std::string ConvertMasterSlideToJson(const MasterSlideInfo& master);
    
    /**
     * 转换布局为JSON
     */
    static std::string ConvertLayoutToJson(const LayoutInfo& layout);
    
    /**
     * 转义JSON字符串
     */
    static std::string EscapeJson(const std::string& s);
};

} // namespace OfficeHelper

