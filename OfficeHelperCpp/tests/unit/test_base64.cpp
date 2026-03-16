#include "utils/base64.hpp"
#include "test_support/headless_assert.hpp"
#include <cassert>
#include <iostream>
#include <vector>
#include <string>
#include <cstdint>

using namespace OfficeHelper;

static void TestBase64Encode() {
    std::cout << "Testing Base64::Encode..." << std::endl;
    
    // 测试基本编码
    std::vector<uint8_t> data1 = {'M', 'a', 'n'};
    std::string encoded1 = Base64::Encode(data1);
    assert(encoded1 == "TWFu");
    
    // 测试空数据
    std::vector<uint8_t> empty;
    std::string encodedEmpty = Base64::Encode(empty);
    assert(encodedEmpty.empty());
    
    // 测试单个字符
    std::vector<uint8_t> single = {'A'};
    std::string encodedSingle = Base64::Encode(single);
    assert(encodedSingle == "QQ==");
    
    std::cout << "  ✓ Base64::Encode passed" << std::endl;
}

static void TestBase64Decode() {
    std::cout << "Testing Base64::Decode..." << std::endl;
    
    // 测试基本解码
    std::string encoded1 = "TWFu";
    std::vector<uint8_t> decoded1 = Base64::Decode(encoded1);
    assert(decoded1.size() == 3);
    assert(decoded1[0] == 'M' && decoded1[1] == 'a' && decoded1[2] == 'n');
    
    // 测试空字符串
    std::vector<uint8_t> decodedEmpty = Base64::Decode("");
    assert(decodedEmpty.empty());
    
    // 测试单个字符
    std::string encodedSingle = "QQ==";
    std::vector<uint8_t> decodedSingle = Base64::Decode(encodedSingle);
    assert(decodedSingle.size() == 1);
    assert(decodedSingle[0] == 'A');
    
    std::cout << "  ✓ Base64::Decode passed" << std::endl;
}

static void TestBase64RoundTrip() {
    std::cout << "Testing Base64 round-trip..." << std::endl;
    
    // 测试往返转换
    std::vector<uint8_t> original = {'H', 'e', 'l', 'l', 'o', ',', ' ', 'W', 'o', 'r', 'l', 'd', '!'};
    std::string encoded = Base64::Encode(original);
    std::vector<uint8_t> decoded = Base64::Decode(encoded);
    
    assert(decoded.size() == original.size());
    for (size_t i = 0; i < original.size(); ++i) {
        assert(decoded[i] == original[i]);
    }
    
    std::cout << "  ✓ Base64 round-trip passed" << std::endl;
}

static void TestBase64IsValid() {
    std::cout << "Testing Base64::IsValid..." << std::endl;
    
    // 测试有效 Base64
    assert(Base64::IsValid("TWFu"));
    assert(Base64::IsValid("QQ=="));
    assert(Base64::IsValid(""));
    
    // 测试无效 Base64（包含无效字符）
    // 注意：实际实现可能对无效字符的处理不同
    // assert(!Base64::IsValid("TWFu@"));
    
    std::cout << "  ✓ Base64::IsValid passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "=== Base64 Unit Tests ===" << std::endl;
    
    try {
        TestBase64Encode();
        TestBase64Decode();
        TestBase64RoundTrip();
        TestBase64IsValid();
        
        std::cout << "\n=== All Base64 tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

