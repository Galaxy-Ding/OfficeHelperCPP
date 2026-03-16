#pragma once

#include <string>
#include <cstdint>

namespace OfficeHelper {

class UnitConverter {
public:
    UnitConverter() = delete; // 静态类
    
    // 常量定义
    static constexpr double EMU_PER_INCH = 914400.0;
    static constexpr double CM_PER_INCH = 2.54;
    static constexpr double POINTS_PER_INCH = 72.0;
    static constexpr double EMU_PER_CM = EMU_PER_INCH / CM_PER_INCH;
    static constexpr double POINTS_PER_CM = POINTS_PER_INCH / CM_PER_INCH;
    
    // EMU 转换
    static double EmuToCm(int64_t emu);
    static int64_t CmToEmu(double cm);
    static double EmuToInches(int64_t emu);
    static int64_t InchesToEmu(double inches);
    
    // Points 转换
    static double PointsToCm(double points);
    static double CmToPoints(double cm);
    static double PointsToInches(double points);
    static double InchesToPoints(double inches);
    
    // Inches 转换
    static double InchesToCm(double inches);
    static double CmToInches(double cm);
    
    // EMU ↔ Points
    static double EmuToPoints(int64_t emu);
    static int64_t PointsToEmu(double points);
    
    // 格式化输出
    static std::string EmuBoxToCmString(
        int64_t x, int64_t y, int64_t width, int64_t height
    );
    static std::string PointsBoxToCmString(
        double x, double y, double width, double height
    );

    /**
     * 将宽高（EMU）格式化为厘米字符串，主要用于调试输出尺寸信息
     * 如：width=2.54cm, height=2.54cm
     */
    static std::string EmuSizeToCmString(
        int64_t width, int64_t height
    );
};

} // namespace OfficeHelper

