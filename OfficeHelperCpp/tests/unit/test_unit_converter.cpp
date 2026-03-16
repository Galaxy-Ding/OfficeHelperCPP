#include "utils/unit_converter.hpp"
#include "test_support/headless_assert.hpp"
#include <cassert>
#include <cmath>
#include <iostream>

using namespace OfficeHelper;

static void TestEmuToCm() {
    std::cout << "Testing EmuToCm..." << std::endl;
    
    // 测试基本转换：1 英寸 = 914400 EMU ≈ 2.54 CM
    int64_t oneInchEmu = 914400;
    double cm = UnitConverter::EmuToCm(oneInchEmu);
    assert(std::abs(cm - 2.54) < 0.01);
    
    // 测试零值
    assert(UnitConverter::EmuToCm(0) == 0.0);
    
    // 测试负值（应该允许，但结果可能为负）
    double negCm = UnitConverter::EmuToCm(-914400);
    assert(std::abs(negCm + 2.54) < 0.01);
    
    std::cout << "  ✓ EmuToCm passed" << std::endl;
}

static void TestCmToEmu() {
    std::cout << "Testing CmToEmu..." << std::endl;
    
    // 测试基本转换：2.54 CM = 914400 EMU
    double oneInchCm = 2.54;
    int64_t emu = UnitConverter::CmToEmu(oneInchCm);
    assert(std::abs(emu - 914400) < 100); // 允许小的舍入误差
    
    // 测试零值
    assert(UnitConverter::CmToEmu(0.0) == 0);
    
    std::cout << "  ✓ CmToEmu passed" << std::endl;
}

static void TestPointsToCm() {
    std::cout << "Testing PointsToCm..." << std::endl;
    
    // 测试基本转换：72 点 = 1 英寸 ≈ 2.54 CM
    double points = 72.0;
    double cm = UnitConverter::PointsToCm(points);
    assert(std::abs(cm - 2.54) < 0.01);
    
    // 测试零值
    assert(UnitConverter::PointsToCm(0.0) == 0.0);
    
    std::cout << "  ✓ PointsToCm passed" << std::endl;
}

static void TestCmToPoints() {
    std::cout << "Testing CmToPoints..." << std::endl;
    
    // 测试基本转换：2.54 CM = 72 点
    double cm = 2.54;
    double points = UnitConverter::CmToPoints(cm);
    assert(std::abs(points - 72.0) < 0.01);
    
    // 测试零值
    assert(UnitConverter::CmToPoints(0.0) == 0.0);
    
    std::cout << "  ✓ CmToPoints passed" << std::endl;
}

static void TestRoundTrip() {
    std::cout << "Testing round-trip conversions..." << std::endl;
    
    // EMU ↔ CM 往返转换
    int64_t originalEmu = 914400;
    double cm = UnitConverter::EmuToCm(originalEmu);
    int64_t convertedEmu = UnitConverter::CmToEmu(cm);
    assert(std::abs(convertedEmu - originalEmu) < 100);
    
    // Points ↔ CM 往返转换
    double originalPoints = 72.0;
    double cm2 = UnitConverter::PointsToCm(originalPoints);
    double convertedPoints = UnitConverter::CmToPoints(cm2);
    assert(std::abs(convertedPoints - originalPoints) < 0.01);
    
    std::cout << "  ✓ Round-trip conversions passed" << std::endl;
}

static void TestFormatting() {
    std::cout << "Testing formatting methods..." << std::endl;
    
    // 测试 EmuBoxToCmString
    std::string boxStr = UnitConverter::EmuBoxToCmString(0, 0, 914400, 914400);
    assert(!boxStr.empty());
    
    // 测试 EmuSizeToCmString
    std::string sizeStr = UnitConverter::EmuSizeToCmString(914400, 914400);
    assert(!sizeStr.empty());
    
    std::cout << "  ✓ Formatting methods passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== UnitConverter Unit Tests ===" << std::endl;
    
    try {
        TestEmuToCm();
        TestCmToEmu();
        TestPointsToCm();
        TestCmToPoints();
        TestRoundTrip();
        TestFormatting();
        
        std::cout << "\n=== All UnitConverter tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

