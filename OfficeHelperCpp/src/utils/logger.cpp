#include "utils/logger.hpp"
#include "utils/path_compat.hpp"
#include <iomanip>
#include <ctime>
#include <filesystem>

namespace OfficeHelper {

// 静态成员初始化
LogLevel Logger::currentLevel_ = LogLevel::Info;
std::unique_ptr<std::ofstream> Logger::logFile_;
std::mutex Logger::logMutex_;
bool Logger::consoleOutput_ = true;
bool Logger::fileOutput_ = false;

void Logger::SetLogLevel(LogLevel level) {
    std::lock_guard<std::mutex> lock(logMutex_);
    currentLevel_ = level;
}

void Logger::SetLogFile(const std::string& filePath) {
    std::lock_guard<std::mutex> lock(logMutex_);
    if (logFile_ && logFile_->is_open()) {
        logFile_->close();
    }
    const std::filesystem::path path = PathCompat::FromUtf8OrAcp(filePath);
    logFile_ = std::make_unique<std::ofstream>(path, std::ios::app);
    if (!logFile_->is_open()) {
        std::cerr << "Failed to open log file: " << filePath << std::endl;
    }
}

void Logger::SetConsoleOutput(bool enabled) {
    std::lock_guard<std::mutex> lock(logMutex_);
    consoleOutput_ = enabled;
}

void Logger::SetFileOutput(bool enabled) {
    std::lock_guard<std::mutex> lock(logMutex_);
    fileOutput_ = enabled;
    if (!enabled && logFile_ && logFile_->is_open()) {
        logFile_->close();
    }
}

void Logger::Log(
    LogLevel level,
    LogLayer layer,
    ProcessNode node,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    if (level < currentLevel_) {
        return; // 低于当前日志级别，不输出
    }
    
    std::lock_guard<std::mutex> lock(logMutex_);
    
    std::string formatted = FormatMessage(level, layer, node, className, functionName, message);
    
    // 输出到控制台
    if (consoleOutput_) {
        std::cout << formatted << std::endl;
    }
    
    // 输出到文件（如果设置了）
    if (fileOutput_ && logFile_ && logFile_->is_open()) {
        *logFile_ << formatted << std::endl;
        logFile_->flush();
    }
}

std::string Logger::FormatMessage(
    LogLevel level,
    LogLayer layer,
    ProcessNode node,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    std::string timeStr = GetCurrentTime();
    std::string levelStr = GetLevelString(level);
    std::string layerStr = GetLayerString(layer);
    std::string nodeStr = GetNodeString(node);
    std::string funcStr = className + "::" + functionName;
    
    return "[" + timeStr + "] [" + levelStr + "] [" + layerStr + "] [" + 
           nodeStr + "] [" + funcStr + "] " + message;
}

void Logger::LogEnter(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& params
) {
    std::string message = "[ENTER]";
    if (!params.empty()) {
        message += " 参数: " + params;
    }
    Log(LogLevel::Trace, layer, ProcessNode::Start, className, functionName, message);
}

void Logger::LogExit(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& result
) {
    std::string message = "[EXIT]";
    if (!result.empty()) {
        message += " 返回值: " + result;
    }
    Log(LogLevel::Trace, layer, ProcessNode::End, className, functionName, message);
}

void Logger::LogStart(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    Log(LogLevel::Info, layer, ProcessNode::Start, className, functionName, message);
}

void Logger::LogEnd(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    Log(LogLevel::Info, layer, ProcessNode::End, className, functionName, message);
}

void Logger::LogStep(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    Log(LogLevel::Debug, layer, ProcessNode::Step, className, functionName, message);
}

void Logger::LogError(
    LogLayer layer,
    const std::string& className,
    const std::string& functionName,
    const std::string& message
) {
    Log(LogLevel::Error, layer, ProcessNode::Error, className, functionName, message);
}

// 便捷方法实现
void Logger::LogApi(LogLevel level, ProcessNode node, 
                    const std::string& className, const std::string& functionName,
                    const std::string& message) {
    Log(level, LogLayer::API, node, className, functionName, message);
}

void Logger::LogCore(LogLevel level, ProcessNode node,
                     const std::string& className, const std::string& functionName,
                     const std::string& message) {
    Log(level, LogLayer::Core, node, className, functionName, message);
}

void Logger::LogElements(LogLevel level, ProcessNode node,
                         const std::string& className, const std::string& functionName,
                         const std::string& message) {
    Log(level, LogLayer::Elements, node, className, functionName, message);
}

void Logger::LogComponents(LogLevel level, ProcessNode node,
                            const std::string& className, const std::string& functionName,
                            const std::string& message) {
    Log(level, LogLayer::Components, node, className, functionName, message);
}

void Logger::LogUtils(LogLevel level, ProcessNode node,
                      const std::string& className, const std::string& functionName,
                      const std::string& message) {
    Log(level, LogLayer::Utils, node, className, functionName, message);
}

void Logger::LogCom(LogLevel level, ProcessNode node,
                    const std::string& className, const std::string& functionName,
                    const std::string& message) {
    Log(level, LogLayer::COM, node, className, functionName, message);
}

// 传统方法实现
void Logger::Debug(const std::string& message) {
    Log(LogLevel::Debug, LogLayer::System, ProcessNode::Step, "System", "Debug", message);
}

void Logger::Info(const std::string& message) {
    Log(LogLevel::Info, LogLayer::System, ProcessNode::Step, "System", "Info", message);
}

void Logger::Warning(const std::string& message) {
    Log(LogLevel::Warning, LogLayer::System, ProcessNode::Step, "System", "Warning", message);
}

void Logger::Error(const std::string& message) {
    Log(LogLevel::Error, LogLayer::System, ProcessNode::Error, "System", "Error", message);
}

void Logger::Success(const std::string& message) {
    Log(LogLevel::Info, LogLayer::System, ProcessNode::Step, "System", "Success", message);
}

void Logger::Progress(const std::string& operation, int current, int total) {
    std::string message = operation + ": " + std::to_string(current) + "/" + std::to_string(total);
    Log(LogLevel::Info, LogLayer::System, ProcessNode::Step, "System", "Progress", message);
}

std::string Logger::GetCurrentTime() {
    auto now = std::chrono::system_clock::now();
    auto time = std::chrono::system_clock::to_time_t(now);
    auto ms = std::chrono::duration_cast<std::chrono::milliseconds>(
        now.time_since_epoch()) % 1000;
    
    std::tm tm;
#ifdef _WIN32
    localtime_s(&tm, &time);
#else
    localtime_r(&time, &tm);
#endif
    
    std::ostringstream oss;
    oss << std::put_time(&tm, "%Y-%m-%d %H:%M:%S");
    oss << "." << std::setfill('0') << std::setw(3) << ms.count();
    
    return oss.str();
}

std::string Logger::GetLevelString(LogLevel level) {
    switch (level) {
        case LogLevel::Trace: return "TRACE";
        case LogLevel::Debug: return "DEBUG";
        case LogLevel::Info: return "INFO";
        case LogLevel::Warning: return "WARN";
        case LogLevel::Error: return "ERROR";
        case LogLevel::Fatal: return "FATAL";
        default: return "UNKNOWN";
    }
}

std::string Logger::GetLayerString(LogLayer layer) {
    switch (layer) {
        case LogLayer::API: return "API";
        case LogLayer::Core: return "CORE";
        case LogLayer::Elements: return "ELEM";
        case LogLayer::Components: return "COMP";
        case LogLayer::Models: return "MODEL";
        case LogLayer::Utils: return "UTIL";
        case LogLayer::COM: return "COM";
        case LogLayer::System: return "SYS";
        default: return "UNKNOWN";
    }
}

std::string Logger::GetNodeString(ProcessNode node) {
    switch (node) {
        case ProcessNode::Start: return "START";
        case ProcessNode::End: return "END";
        case ProcessNode::Step: return "STEP";
        case ProcessNode::Checkpoint: return "CHECK";
        case ProcessNode::Branch: return "BRANCH";
        case ProcessNode::Loop: return "LOOP";
        case ProcessNode::Error: return "ERROR";
        default: return "UNKNOWN";
    }
}

} // namespace OfficeHelper

