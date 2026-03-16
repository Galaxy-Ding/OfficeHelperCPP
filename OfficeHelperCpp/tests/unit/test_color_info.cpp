#include "models/color_info.hpp"
#include "test_support/headless_assert.hpp"
#include <cassert>
#include <iostream>

using namespace OfficeHelper;

static void TestColorInfoValidation() {
    std::cout << "Testing ColorInfo validation..." << std::endl;
    
    ColorInfo color1;
    assert(!color1.IsValid()); // 空颜色无效
    
    ColorInfo color2;
    color2.type = "rgb";
    color2.r = 255;
    color2.g = 128;
    color2.b = 64;
    assert(color2.IsValid());
    
    std::cout << "  ✓ ColorInfo validation passed" << std::endl;
}

static void TestToHexString() {
    std::cout << "Testing ToHexString..." << std::endl;
    
    ColorInfo color;
    color.type = "rgb";
    color.r = 255;
    color.g = 0;
    color.b = 0;
    
    std::string hex = color.ToHexString();
    assert(hex == "ff0000" || hex == "FF0000"); // 可能大小写不同
    
    ColorInfo color2;
    color2.type = "rgb";
    color2.r = 128;
    color2.g = 128;
    color2.b = 128;
    
    std::string hex2 = color2.ToHexString();
    assert(hex2 == "808080" || hex2 == "808080");
    
    std::cout << "  ✓ ToHexString passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== ColorInfo Unit Tests ===" << std::endl;
    
    try {
        TestColorInfoValidation();
        TestToHexString();
        
        std::cout << "\n=== All ColorInfo tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

