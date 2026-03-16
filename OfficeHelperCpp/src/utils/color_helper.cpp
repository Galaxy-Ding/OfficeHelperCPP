#include "utils/color_helper.hpp"
#include "utils/logger.hpp"
#include <pugixml.hpp>
#include <sstream>
#include <iomanip>
#include <cctype>

namespace OfficeHelper {

namespace {

void ParseColorTransforms(pugi::xml_node colorValueNode, ColorInfo& colorInfo) {
    if (!colorValueNode) {
        return;
    }

    pugi::xml_node lumMod = colorValueNode.child("a:lumMod");
    if (lumMod && lumMod.attribute("val")) {
        colorInfo.hasLumMod = true;
        colorInfo.lumMod = lumMod.attribute("val").as_int(0);
    }

    pugi::xml_node lumOff = colorValueNode.child("a:lumOff");
    if (lumOff && lumOff.attribute("val")) {
        colorInfo.hasLumOff = true;
        colorInfo.lumOff = lumOff.attribute("val").as_int(0);
    }

    pugi::xml_node tint = colorValueNode.child("a:tint");
    if (tint && tint.attribute("val")) {
        colorInfo.hasTint = true;
        colorInfo.tint = tint.attribute("val").as_int(0);
    }

    pugi::xml_node satMod = colorValueNode.child("a:satMod");
    if (satMod && satMod.attribute("val")) {
        colorInfo.hasSatMod = true;
        colorInfo.satMod = satMod.attribute("val").as_int(0);
    }
}

} // namespace

ColorInfo ColorHelper::ParseColor(pugi::xml_node colorNode) {
    ColorInfo colorInfo;
    
    if (!colorNode) {
        return colorInfo;
    }
    
    // 检查 RGB 颜色
    pugi::xml_node srgbClr = colorNode.child("a:srgbClr");
    if (srgbClr) {
        return ParseRgbColor(srgbClr);
    }

    // 检查主题色
    pugi::xml_node schemeClr = colorNode.child("a:schemeClr");
    if (schemeClr) {
        colorInfo.type = "theme";
        colorInfo.themeColor = schemeClr.attribute("val").as_string("");
        ParseColorTransforms(schemeClr, colorInfo);
        return colorInfo;
    }
    
    // TODO: 支持其他颜色格式（HSL、主题颜色等）
    
    return colorInfo;
}

ColorInfo ColorHelper::ParseRgbColor(pugi::xml_node rgbNode) {
    ColorInfo colorInfo;
    colorInfo.type = "rgb";
    
    // 读取 RGB 值（十六进制字符串）
    std::string hex = rgbNode.attribute("val").as_string("");
    if (!hex.empty()) {
        if (hex[0] == '#') {
            hex = hex.substr(1);
        }
        colorInfo.originalHex = hex;
        uint8_t r, g, b;
        HexToRgb(hex, r, g, b);
        colorInfo.r = r;
        colorInfo.g = g;
        colorInfo.b = b;
    }

    ParseColorTransforms(rgbNode, colorInfo);
    
    return colorInfo;
}

std::string ColorHelper::RgbToHex(uint8_t r, uint8_t g, uint8_t b) {
    std::stringstream ss;
    ss << std::hex << std::uppercase << std::setfill('0')
       << std::setw(2) << static_cast<int>(r)
       << std::setw(2) << static_cast<int>(g)
       << std::setw(2) << static_cast<int>(b);
    return ss.str();
}

void ColorHelper::HexToRgb(const std::string& hex, uint8_t& r, uint8_t& g, uint8_t& b) {
    r = g = b = 0;
    
    std::string cleanHex = hex;
    // 移除 # 前缀
    if (!cleanHex.empty() && cleanHex[0] == '#') {
        cleanHex = cleanHex.substr(1);
    }
    
    if (cleanHex.length() == 6) {
        // 解析 RRGGBB
        unsigned long value = std::stoul(cleanHex, nullptr, 16);
        r = static_cast<uint8_t>((value >> 16) & 0xFF);
        g = static_cast<uint8_t>((value >> 8) & 0xFF);
        b = static_cast<uint8_t>(value & 0xFF);
    }
}

} // namespace OfficeHelper

