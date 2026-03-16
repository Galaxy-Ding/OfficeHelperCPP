#include "utils/logger.hpp"
#include <cassert>
#include <iostream>
#include <fstream>
#include <filesystem>

using namespace OfficeHelper;

static void TestLoggerBasic() {
    std::cout << "Testing Logger basic functionality..." << std::endl;
    
    // 设置日志级别
    Logger::SetLogLevel(LogLevel::Info);
    Logger::SetConsoleOutput(true);
    Logger::SetFileOutput(false);
    
    // 测试各种日志方法
    Logger::Debug("Debug message");
    Logger::Info("Info message");
    Logger::Warning("Warning message");
    Logger::Error("Error message");
    Logger::Success("Success message");
    
    std::cout << "  ✓ Logger basic functionality passed" << std::endl;
}

static void TestLoggerLayers() {
    std::cout << "Testing Logger layers..." << std::endl;
    
    Logger::LogApi(LogLevel::Info, ProcessNode::Start, "TestClass", "TestMethod", "API test");
    Logger::LogCore(LogLevel::Info, ProcessNode::Step, "TestClass", "TestMethod", "Core test");
    Logger::LogUtils(LogLevel::Info, ProcessNode::Step, "TestClass", "TestMethod", "Utils test");
    
    std::cout << "  ✓ Logger layers passed" << std::endl;
}

static void TestLoggerFunctionTracking() {
    std::cout << "Testing Logger function tracking..." << std::endl;
    
    Logger::SetLogLevel(LogLevel::Trace);
    
    Logger::LogEnter(LogLayer::Utils, "TestClass", "TestFunction", "param1=value1");
    Logger::LogStep(LogLayer::Utils, "TestClass", "TestFunction", "执行步骤");
    Logger::LogExit(LogLayer::Utils, "TestClass", "TestFunction", "result=success");
    
    std::cout << "  ✓ Logger function tracking passed" << std::endl;
}

static void TestLoggerFileOutput() {
    std::cout << "Testing Logger file output..." << std::endl;
    
    std::string testLogFile = "test_logger_output.log";
    
    // 清理旧文件
    if (std::filesystem::exists(testLogFile)) {
        std::filesystem::remove(testLogFile);
    }
    
    Logger::SetLogFile(testLogFile);
    Logger::SetFileOutput(true);
    Logger::SetConsoleOutput(false);
    
    Logger::Info("Test log message");
    
    // 检查文件是否创建
    assert(std::filesystem::exists(testLogFile));
    
    // 清理
    Logger::SetFileOutput(false);
    if (std::filesystem::exists(testLogFile)) {
        std::filesystem::remove(testLogFile);
    }
    
    std::cout << "  ✓ Logger file output passed" << std::endl;
}

// 如果使用简单测试框架，提供主函数
#ifndef GTEST_FOUND
int main() {
    std::cout << "=== Logger Unit Tests ===" << std::endl;
    
    try {
        TestLoggerBasic();
        TestLoggerLayers();
        TestLoggerFunctionTracking();
        TestLoggerFileOutput();
        
        std::cout << "\n=== All Logger tests passed! ===" << std::endl;
        return 0;
    } catch (const std::exception& ex) {
        std::cerr << "Test failed: " << ex.what() << std::endl;
        return 1;
    }
}
#endif

