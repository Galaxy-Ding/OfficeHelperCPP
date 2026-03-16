#pragma once

#include <string>
#include <vector>
#include <cstdint>

namespace OfficeHelper {

// 前向声明，避免与 json/color_transform_json_data.hpp 中的定义冲突
// 注意：ColorInfo 中的 transforms 字段目前未使用，如果需要使用，应该使用 json/color_transform_json_data.hpp 中的定义
struct ColorInfo {
    std::string type = "none"; // "rgb", "hsl", "theme", "none"
    
    // RGB 颜色
    uint8_t r = 0;
    uint8_t g = 0;
    uint8_t b = 0;
    std::string originalHex;
    
    // HSL 颜色
    double h = 0.0;
    double s = 0.0;
    double l = 0.0;
    
    // 主题颜色
    std::string themeColor;

    // 颜色变换
    bool hasLumMod = false;
    int lumMod = 0;
    bool hasLumOff = false;
    int lumOff = 0;
    bool hasTint = false;
    int tint = 0;
    bool hasSatMod = false;
    int satMod = 0;
    
    // 颜色变换（已废弃，未使用）
    // std::vector<ColorTransformJsonData> transforms;
    
    // 辅助方法
    bool IsValid() const {
        return type != "none";
    }
    
    std::string ToHexString() const;
};

} // namespace OfficeHelper

