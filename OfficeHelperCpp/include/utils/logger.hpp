#pragma once

#include <string>
#include <iostream>
#include <fstream>
#include <memory>
#include <mutex>
#include <chrono>
#include <sstream>

namespace OfficeHelper {

enum class LogLevel {
    Trace = 0,    // 最详细，所有日志（包括函数进入/退出）
    Debug = 1,    // 调试信息，详细的执行流程
    Info = 2,     // 一般信息，关键操作
    Warning = 3,  // 警告信息
    Error = 4,    // 错误信息
    Fatal = 5     // 致命错误
};

enum class LogLayer {
    API,           // API 层
    Core,          // Core 层
    Elements,      // Elements 层
    Components,    // Components 层
    Models,        // Models 层
    Utils,         // Utils 层
    COM,           // COM Interop 层
    System         // 系统层
};

enum class ProcessNode {
    Start,      // 开始
    End,        // 结束
    Step,       // 步骤
    Checkpoint, // 检查点
    Branch,     // 分支
    Loop,       // 循环
    Error       // 错误节点
};

class Logger {
public:
    Logger() = delete; // 静态类
    
    // ========== 配置方法 ==========
    
    /**
     * 设置日志级别
     */
    static void SetLogLevel(LogLevel level);
    
    /**
     * 设置日志输出文件
     */
    static void SetLogFile(const std::string& filePath);
    
    /**
     * 启用/禁用控制台输出
     */
    static void SetConsoleOutput(bool enabled);
    
    /**
     * 启用/禁用文件输出
     */
    static void SetFileOutput(bool enabled);
    
    // ========== 基础日志方法 ==========
    
    /**
     * 记录日志（完整参数）
     */
    static void Log(
        LogLevel level,
        LogLayer layer,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    // ========== 便捷方法（带层级和节点） ==========
    
    /**
     * API 层日志
     */
    static void LogApi(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * Core 层日志
     */
    static void LogCore(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * Elements 层日志
     */
    static void LogElements(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * Components 层日志
     */
    static void LogComponents(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * Utils 层日志
     */
    static void LogUtils(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * COM 层日志
     */
    static void LogCom(
        LogLevel level,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    // ========== 函数追踪方法 ==========
    
    /**
     * 记录函数进入（Trace 级别）
     */
    static void LogEnter(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& params = ""
    );
    
    /**
     * 记录函数退出（Trace 级别）
     */
    static void LogExit(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& result = ""
    );
    
    // ========== 快捷方法（常用组合） ==========
    
    /**
     * 记录操作开始（Info 级别）
     */
    static void LogStart(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * 记录操作结束（Info 级别）
     */
    static void LogEnd(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * 记录步骤（Debug 级别）
     */
    static void LogStep(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    /**
     * 记录错误（Error 级别）
     */
    static void LogError(
        LogLayer layer,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    // ========== 传统方法（向后兼容） ==========
    
    static void Debug(const std::string& message);
    static void Info(const std::string& message);
    static void Warning(const std::string& message);
    static void Error(const std::string& message);
    static void Success(const std::string& message);
    static void Progress(const std::string& operation, int current, int total);

private:
    static std::string FormatMessage(
        LogLevel level,
        LogLayer layer,
        ProcessNode node,
        const std::string& className,
        const std::string& functionName,
        const std::string& message
    );
    
    static std::string GetLevelString(LogLevel level);
    static std::string GetLayerString(LogLayer layer);
    static std::string GetNodeString(ProcessNode node);
    static std::string GetCurrentTime();
    
    static LogLevel currentLevel_;
    static std::unique_ptr<std::ofstream> logFile_;
    static std::mutex logMutex_;
    static bool consoleOutput_;
    static bool fileOutput_;
};

} // namespace OfficeHelper

