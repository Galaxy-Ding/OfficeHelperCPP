#pragma once

#include "models/color_info.hpp"
#include <string>

// 前向声明
namespace pugi {
    class xml_node;
}

namespace OfficeHelper {

/**
 * 颜色处理工具类
 * 处理各种颜色格式的转换和解析
 */
class ColorHelper {
public:
    ColorHelper() = delete; // 静态类
    
    /**
     * 从 OpenXML 节点解析颜色
     * @param colorNode 颜色节点（如 a:solidFill, a:srgbClr 等）
     * @return ColorInfo 对象
     */
    static ColorInfo ParseColor(pugi::xml_node colorNode);
    
    /**
     * 解析 RGB 颜色
     * @param rgbNode a:srgbClr 节点
     * @return ColorInfo 对象
     */
    static ColorInfo ParseRgbColor(pugi::xml_node rgbNode);
    
    /**
     * RGB 转十六进制字符串
     * @param r 红色分量 (0-255)
     * @param g 绿色分量 (0-255)
     * @param b 蓝色分量 (0-255)
     * @return 十六进制字符串（如 "FF0000"）
     */
    static std::string RgbToHex(uint8_t r, uint8_t g, uint8_t b);
    
    /**
     * 十六进制字符串转 RGB
     * @param hex 十六进制字符串（如 "FF0000" 或 "#FF0000"）
     * @return RGB 分量 (r, g, b)
     */
    static void HexToRgb(const std::string& hex, uint8_t& r, uint8_t& g, uint8_t& b);
};

} // namespace OfficeHelper

