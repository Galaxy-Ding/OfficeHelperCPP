#pragma once

#include "utils/unit_converter.hpp"

namespace OfficeHelper {

/**
 * VSTO 辅助工具类（已重构，移除 COM 依赖）
 * 提供单位转换等通用辅助函数
 * 
 * 注意：此类已移除所有 COM 相关函数，仅保留单位转换功能
 * 如需字符串转换等功能，请使用其他工具类
 */
class VstoHelper {
public:
    VstoHelper() = delete; // 静态类
    
    /**
     * 厘米转点（Points）
     */
    static double CmToPoints(double cm);
    
    /**
     * 点转厘米
     */
    static double PointsToCm(double points);
};

} // namespace OfficeHelper

