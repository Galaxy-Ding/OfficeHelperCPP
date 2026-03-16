/**
 * Basic unit test entry (internal minimal framework).
 *
 * Note: these tests must be automation-friendly on Windows.
 * Avoid CRT modal dialogs by configuring headless assert behavior.
 */

#ifndef GTEST_FOUND

#include "test_support/headless_assert.hpp"

#include "models/color_info.hpp"
#include "models/shape_bounds.hpp"
#include "utils/logger.hpp"
#include "utils/unit_converter.hpp"

#include <iostream>
#include <sstream>
#include <stdexcept>

using namespace OfficeHelper;

static void OH_Require(bool cond, const char* expr, const char* file, int line) {
    if (cond) return;
    std::ostringstream oss;
    oss << "REQUIRE failed: " << expr << " (" << file << ":" << line << ")";
    throw std::runtime_error(oss.str());
}
#define OH_REQUIRE(x) OH_Require((x), #x, __FILE__, __LINE__)

static void TestLogger() {
    std::cout << "=== [UTIL-LOG-001] Logger basic calls ===" << std::endl;
    Logger::SetLogLevel(LogLevel::Trace);
    Logger::SetConsoleOutput(true);

    Logger::Info("logger info");
    Logger::Debug("logger debug");
    Logger::Warning("logger warning");
    Logger::Error("logger error");
    Logger::Success("logger success");
}

static void TestUnitConverter() {
    std::cout << "=== [UTIL-UNIT-001] UnitConverter conversions ===" << std::endl;

    // 1cm ≈ 360000 EMU (914400 EMU = 2.54cm)
    const int64_t emu = 360000;
    const double cm = UnitConverter::EmuToCm(emu);
    std::cout << emu << " EMU = " << cm << " CM" << std::endl;
    OH_REQUIRE(cm > 0.99 && cm < 1.01);

    const double testCm = 1.0;
    const int64_t testEmu = UnitConverter::CmToEmu(testCm);
    std::cout << testCm << " CM = " << testEmu << " EMU" << std::endl;
    OH_REQUIRE(testEmu > 0);

    // 72 points = 1 inch = 2.54 cm
    const double points = 72.0;
    const double pointsToCm = UnitConverter::PointsToCm(points);
    std::cout << points << " Points = " << pointsToCm << " CM" << std::endl;
    OH_REQUIRE(pointsToCm > 2.53 && pointsToCm < 2.55);
}

static void TestColorInfo() {
    std::cout << "=== [UTIL-COLOR-001] ColorInfo hex formatting ===" << std::endl;
    ColorInfo color;
    color.type = "rgb";
    color.r = 255;
    color.g = 128;
    color.b = 64;

    OH_REQUIRE(color.IsValid());
    const std::string hex = color.ToHexString();
    std::cout << "Color hex: " << hex << std::endl;
    OH_REQUIRE(hex == "ff8040");
}

static void TestShapeBounds() {
    std::cout << "=== [UTIL-BOUNDS-001] ShapeBounds basic validity ===" << std::endl;
    ShapeBounds bounds;
    bounds.x = 1.0;
    bounds.y = 2.0;
    bounds.width = 10.0;
    bounds.height = 5.0;
    bounds.rotation = 45.0;

    OH_REQUIRE(bounds.IsValid());
    std::cout << "Bounds: x=" << bounds.x << ", y=" << bounds.y << ", w=" << bounds.width << ", h=" << bounds.height
              << std::endl;
}

int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();

    std::cout << "========================================" << std::endl;
    std::cout << "  OfficeHelperCpp Unit Tests (Main)" << std::endl;
    std::cout << "========================================\n" << std::endl;

    try {
        TestLogger();
        TestUnitConverter();
        TestColorInfo();
        TestShapeBounds();

        std::cout << "\n========================================" << std::endl;
        std::cout << "  All Unit Tests Passed!" << std::endl;
        std::cout << "========================================" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "\nTest failed: " << ex.what() << std::endl;
        return 1;
    }
}

#else

#include <gtest/gtest.h>

#endif
