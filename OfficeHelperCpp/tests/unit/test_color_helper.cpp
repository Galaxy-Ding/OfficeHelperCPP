#include "utils/color_helper.hpp"
#include "test_support/headless_assert.hpp"
#include "models/color_info.hpp"
#include <cassert>
#include <iostream>

using namespace OfficeHelper;

static void TestRgbToHex() {
    std::cout << "Testing RgbToHex..." << std::endl;
    
    // 测试基本 RGB 转十六进制
    std::string hex1 = ColorHelper::RgbToHex(255, 0, 0);
    assert(hex1 == "FF0000");
    
    std::string hex2 = ColorHelper::RgbToHex(0, 255, 0);
    assert(hex2 == "00FF00");
    
    std::string hex3 = ColorHelper::RgbToHex(0, 0, 255);
    assert(hex3 == "0000FF");
    
    std::string hex4 = ColorHelper::RgbToHex(128, 128, 128);
    assert(hex4 == "808080");
    
    std::cout << "  ✓ RgbToHex passed" << std::endl;
}

static void TestHexToRgb() {
    std::cout << "Testing HexToRgb..." << std::endl;
    
    uint8_t r, g, b;
    
    // 测试基本十六进制转 RGB
    ColorHelper::HexToRgb("FF0000", r, g, b);
    assert(r == 255 && g == 0 && b == 0);
    
    ColorHelper::HexToRgb("00FF00", r, g, b);
    assert(r == 0 && g == 255 && b == 0);
    
    ColorHelper::HexToRgb("0000FF", r, g, b);
    assert(r == 0 && g == 0 && b == 255);
    
    ColorHelper::HexToRgb("808080", r, g, b);
    assert(r == 128 && g == 128 && b == 128);
    
    // 测试小写
    ColorHelper::HexToRgb("ff00ff", r, g, b);
    assert(r == 255 && g == 0 && b == 255);
    
    std::cout << "  ✓ HexToRgb passed" << std::endl;
}

static void TestRoundTrip() {
    std::cout << "Testing round-trip conversion..." << std::endl;
    
    // RGB → Hex → RGB 往返转换
    uint8_t originalR = 123, originalG = 45, originalB = 67;
    std::string hex = ColorHelper::RgbToHex(originalR, originalG, originalB);
    
    uint8_t convertedR, convertedG, convertedB;
    ColorHelper::HexToRgb(hex, convertedR, convertedG, convertedB);
    
    assert(convertedR == originalR);
    assert(convertedG == originalG);
    assert(convertedB == originalB);
    
    std::cout << "  ✓ Round-trip conversion passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== ColorHelper Unit Tests ===" << std::endl;
    
    try {
        TestRgbToHex();
        TestHexToRgb();
        TestRoundTrip();
        
        std::cout << "\n=== All ColorHelper tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

