#include "api/office_helper_wrapper.hpp"
#include "utils/logger.hpp"
#include "test_support/headless_assert.hpp"
#include <iostream>
#include <filesystem>
#include <fstream>
#include <cassert>

using namespace OfficeHelper;

/**
 * 集成测试：端到端测试
 * 
 * 注意：这些测试需要：
 * 1. 实际的 PPTX 测试文件
 * 2. Microsoft Office 已安装（用于写入测试）
 * 3. 测试数据目录
 */

void TestAnalyzePowerPoint() {
    std::cout << "=== Testing AnalyzePowerPoint ===" << std::endl;
    
    // 设置日志
    Logger::SetLogLevel(LogLevel::Info);
    Logger::SetConsoleOutput(true);
    
    // 测试文件路径（需要根据实际情况调整）
    std::string testFile = "test_ppt/26xdemo2.pptx";
    
    if (!std::filesystem::exists(testFile)) {
        std::cout << "  ⚠ Test file not found: " << testFile << std::endl;
        std::cout << "  Skipping AnalyzePowerPoint test" << std::endl;
        return;
    }
    
    std::cout << "  Testing with file: " << testFile << std::endl;
    
    // 测试 AnalyzePowerPoint
    std::string jsonResult = OfficeHelperWrapper::AnalyzePowerPoint(testFile);
    
    if (jsonResult.empty()) {
        std::cerr << "  ✗ AnalyzePowerPoint returned empty result" << std::endl;
        return;
    }
    
    // 检查是否包含错误
    if (jsonResult.find("\"error\"") != std::string::npos) {
        std::cerr << "  ✗ AnalyzePowerPoint returned error: " << jsonResult << std::endl;
        return;
    }
    
    std::cout << "  ✓ AnalyzePowerPoint succeeded" << std::endl;
    std::cout << "  Result length: " << jsonResult.length() << " characters" << std::endl;
}

void TestAnalyzePowerPointToFile() {
    std::cout << "\n=== Testing AnalyzePowerPointToFile ===" << std::endl;
    
    std::string testFile = "test_ppt/26xdemo2.pptx";
    std::string outputFile = "test_output/integration_test_output.json";
    
    if (!std::filesystem::exists(testFile)) {
        std::cout << "  ⚠ Test file not found: " << testFile << std::endl;
        std::cout << "  Skipping AnalyzePowerPointToFile test" << std::endl;
        return;
    }
    
    // 确保输出目录存在
    std::filesystem::create_directories("test_output");
    
    std::cout << "  Testing with file: " << testFile << std::endl;
    std::cout << "  Output file: " << outputFile << std::endl;
    
    bool success = OfficeHelperWrapper::AnalyzePowerPointToFile(testFile, outputFile);
    
    if (!success) {
        std::cerr << "  ✗ AnalyzePowerPointToFile failed" << std::endl;
        return;
    }
    
    // 检查输出文件是否存在
    if (!std::filesystem::exists(outputFile)) {
        std::cerr << "  ✗ Output file was not created" << std::endl;
        return;
    }
    
    // 检查文件大小
    auto fileSize = std::filesystem::file_size(outputFile);
    if (fileSize == 0) {
        std::cerr << "  ✗ Output file is empty" << std::endl;
        return;
    }
    
    std::cout << "  ✓ AnalyzePowerPointToFile succeeded" << std::endl;
    std::cout << "  Output file size: " << fileSize << " bytes" << std::endl;
}

void TestWritePowerPointFromJson() {
    std::cout << "\n=== Testing WritePowerPointFromJson ===" << std::endl;
    
    // 这个测试需要：
    // 1. 模板 PPTX 文件
    // 2. 有效的 JSON 数据
    // 3. Microsoft Office 已安装
    
    std::cout << "  ⚠ WritePowerPointFromJson test requires:" << std::endl;
    std::cout << "    - Template PPTX file" << std::endl;
    std::cout << "    - Valid JSON data" << std::endl;
    std::cout << "    - Microsoft Office installed" << std::endl;
    std::cout << "  Skipping WritePowerPointFromJson test" << std::endl;
}

void TestFileExists() {
    std::cout << "\n=== Testing FileExists ===" << std::endl;
    
    // 测试存在的文件
    std::string testFile = "test_ppt/26xdemo2.pptx";
    if (std::filesystem::exists(testFile)) {
        bool exists = OfficeHelperWrapper::FileExists(testFile);
        assert(exists);
        std::cout << "  ✓ FileExists(true) passed" << std::endl;
    }
    
    // 测试不存在的文件
    bool notExists = OfficeHelperWrapper::FileExists("nonexistent_file.pptx");
    assert(!notExists);
    std::cout << "  ✓ FileExists(false) passed" << std::endl;
}

void TestGetVersion() {
    std::cout << "\n=== Testing GetVersion ===" << std::endl;
    
    std::string version = OfficeHelperWrapper::GetVersion();
    assert(!version.empty());
    std::cout << "  ✓ GetVersion returned: " << version << std::endl;
}

void TestGetLibraryInfo() {
    std::cout << "\n=== Testing GetLibraryInfo ===" << std::endl;
    
    std::string info = OfficeHelperWrapper::GetLibraryInfo();
    assert(!info.empty());
    std::cout << "  ✓ GetLibraryInfo returned JSON info" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    OfficeHelperTestSupport::ConfigureHeadlessAssertBehavior();
    std::cout << "========================================" << std::endl;
    std::cout << "  OfficeHelperCpp Integration Tests" << std::endl;
    std::cout << "========================================\n" << std::endl;
    
    try {
        TestFileExists();
        TestGetVersion();
        TestGetLibraryInfo();
        TestAnalyzePowerPoint();
        TestAnalyzePowerPointToFile();
        TestWritePowerPointFromJson();
        
        std::cout << "\n========================================" << std::endl;
        std::cout << "  Integration Tests Completed" << std::endl;
        std::cout << "========================================" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "\n✗ Integration test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

