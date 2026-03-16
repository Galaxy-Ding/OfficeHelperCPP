#include "utils/unit_converter.hpp"
#include "utils/logger.hpp"
#include <sstream>
#include <iomanip>

namespace OfficeHelper {

double UnitConverter::EmuToCm(int64_t emu) {
    Logger::LogUtils(LogLevel::Trace, ProcessNode::Step,
        "UnitConverter", "EmuToCm",
        "转换: " + std::to_string(emu) + " EMU");
    
    double cm = static_cast<double>(emu) / EMU_PER_CM;
    
    Logger::LogUtils(LogLevel::Trace, ProcessNode::Step,
        "UnitConverter", "EmuToCm",
        "结果: " + std::to_string(cm) + " CM");
    
    return cm;
}

int64_t UnitConverter::CmToEmu(double cm) {
    return static_cast<int64_t>(cm * EMU_PER_CM);
}

double UnitConverter::EmuToInches(int64_t emu) {
    return static_cast<double>(emu) / EMU_PER_INCH;
}

int64_t UnitConverter::InchesToEmu(double inches) {
    return static_cast<int64_t>(inches * EMU_PER_INCH);
}

double UnitConverter::PointsToCm(double points) {
    return points / POINTS_PER_CM;
}

double UnitConverter::CmToPoints(double cm) {
    return cm * POINTS_PER_CM;
}

double UnitConverter::PointsToInches(double points) {
    return points / POINTS_PER_INCH;
}

double UnitConverter::InchesToPoints(double inches) {
    return inches * POINTS_PER_INCH;
}

double UnitConverter::InchesToCm(double inches) {
    return inches * CM_PER_INCH;
}

double UnitConverter::CmToInches(double cm) {
    return cm / CM_PER_INCH;
}

double UnitConverter::EmuToPoints(int64_t emu) {
    double inches = EmuToInches(emu);
    return InchesToPoints(inches);
}

int64_t UnitConverter::PointsToEmu(double points) {
    double inches = PointsToInches(points);
    return InchesToEmu(inches);
}

std::string UnitConverter::EmuBoxToCmString(
    int64_t x, int64_t y, int64_t width, int64_t height
) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(2);
    oss << "x=" << EmuToCm(x) << "cm, y=" << EmuToCm(y) << "cm, ";
    oss << "width=" << EmuToCm(width) << "cm, height=" << EmuToCm(height) << "cm";
    return oss.str();
}

std::string UnitConverter::PointsBoxToCmString(
    double x, double y, double width, double height
) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(2);
    oss << "x=" << PointsToCm(x) << "cm, y=" << PointsToCm(y) << "cm, ";
    oss << "width=" << PointsToCm(width) << "cm, height=" << PointsToCm(height) << "cm";
    return oss.str();
}

std::string UnitConverter::EmuSizeToCmString(
    int64_t width, int64_t height
) {
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(2);
    oss << "width=" << EmuToCm(width) << "cm, height=" << EmuToCm(height) << "cm";
    return oss.str();
}

} // namespace OfficeHelper

